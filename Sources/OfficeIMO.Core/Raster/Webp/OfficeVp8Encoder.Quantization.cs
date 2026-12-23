#if NET10_0_OR_GREATER
using System.Runtime.Intrinsics;
#endif

namespace OfficeIMO.Drawing;

internal sealed partial class OfficeVp8Encoder {
    // Costs weigh squared error, 12 bits to the left, against bits times a rate weight. Error is measured on the
    // coefficients, which are twice as large as an orthonormal transform's.
    private const int ErrorShift = 12;
    // A second-order coefficient is twice as large again.
    private const int SecondOrderErrorShift = ErrorShift - 2;

    private Quantizer _lumaQuantizer, _secondOrderQuantizer, _chromaQuantizer;
    private long _rateWeight, _chromaRateWeight;
    // Bits against absolute differences, for picking the modes worth transforming.
    private int _screeningWeight;
    private readonly int[] _magnitudes = new int[CoefficientsPerBlock];
    // The cheapest path to each coefficient, for the nearest level and for the one below it.
    private readonly int[] _pathLevels = new int[2 * CoefficientsPerBlock];
    private readonly int[] _pathSources = new int[2 * CoefficientsPerBlock];

    private readonly struct Quantizer {
        internal const int InverseBits = 17;
        internal Quantizer(int dc, int ac) {
            Dc = dc;
            Ac = ac;
            InverseDc = (1 << InverseBits) / dc;
            InverseAc = (1 << InverseBits) / ac;
        }

        internal int Dc { get; }
        internal int Ac { get; }
        internal int InverseDc { get; }
        internal int InverseAc { get; }
    }

    private static int QualityToQuantizerIndex(int quality) {
        double loss = 1D - quality / 100D;
        return (int)Math.Round(Math.Pow(loss, 1.35D) * (127D - 38D * loss));
    }

    private void SetQuantizer(int index) {
        int dc = OfficeVp8Tables.DcQlookup[index], ac = OfficeVp8Tables.AcQlookup[index];
        _lumaQuantizer = new Quantizer(dc, ac);
        _secondOrderQuantizer = new Quantizer(dc * 2, Math.Max(8, ac * 155 / 100));
        _chromaQuantizer = new Quantizer(Math.Min(132, dc), ac);
        // The weights grow with the square of the step, as the error does. Decoded colors depend on chroma more than
        // its error shows, so its bits weigh half as much.
        _rateWeight = ac * ac * 9 / 8;
        _chromaRateWeight = _rateWeight / 2;
        _screeningWeight = ac * 35 / 100;
    }

    // Close to where decoded images have the least error; stronger filters blur detail.
    private static int GetLoopFilterLevel(int quantizerIndex) => quantizerIndex / 2;

    /// <summary>Returns the error and rate of a block as one cost, with every level rounded on its own.</summary>
    private long EstimateBlock(int[] coefficients, int blockType, int context, in Quantizer quantizer) {
        int[] levels = _estimatedLevels;
        const int rounding = (int)((1 << Quantizer.InverseBits) * 0.4);
        long error;
        bool empty;
#if NET10_0_OR_GREATER
        if (Vector128.IsHardwareAccelerated) {
            Vector128<int> step = Vector128.Create(quantizer.Ac), inverse = Vector128.Create(quantizer.InverseAc), half = Vector128.Create(rounding);
            Vector128<int> any = default, sum = default;
            for (int at = 0; at < CoefficientsPerBlock; at += 4) {
                Vector128<int> magnitude = Vector128.Abs(Vector128.Create(coefficients.AsSpan(at, 4)));
                Vector128<int> rowStep = at == 0 ? step.WithElement(0, quantizer.Dc) : step;
                Vector128<int> level = (magnitude * (at == 0 ? inverse.WithElement(0, quantizer.InverseDc) : inverse) + half) >> Quantizer.InverseBits;
                level.CopyTo(levels, at);
                any |= level;
                Vector128<int> difference = magnitude - level * rowStep;
                sum += difference * difference;
            }
            error = Vector128.Sum(sum);
            empty = any == Vector128<int>.Zero;
        } else
#endif
        {
            int any = 0, sum = 0;
            for (int at = 0; at < CoefficientsPerBlock; at++) {
                int magnitude = Math.Abs(coefficients[at]);
                int level = (magnitude * (at == 0 ? quantizer.InverseDc : quantizer.InverseAc) + rounding) >> Quantizer.InverseBits;
                levels[at] = level;
                any |= level;
                int difference = magnitude - level * (at == 0 ? quantizer.Dc : quantizer.Ac);
                sum += difference * difference;
            }
            error = sum;
            empty = any == 0;
        }
        int[] costs = _tokenCosts;
        int typeAt = blockType * CoefficientBands * CoefficientContexts * CostStride;
        int row = typeAt + context * CostStride;
        if (empty) return (error << ErrorShift) + _rateWeight * costs[row + EndCost];
        int last = CoefficientsPerBlock - 1;
        while (levels[ZigZag[last]] == 0) last--;
        int rate = 0;
        bool previousWasZero = false;
        for (int index = 0; index <= last; index++) {
            row = typeAt + (CoefficientBand[index] * CoefficientContexts + context) * CostStride;
            int level = levels[ZigZag[index]];
            if (!previousWasZero) rate += costs[row + ContinueCost];
            rate += costs[row + LevelTokens[level]] + LevelExtraCosts[level];
            previousWasZero = level == 0;
            context = level > 1 ? 2 : level;
        }
        if (last < CoefficientsPerBlock - 1) {
            rate += costs[typeAt + (CoefficientBand[last + 1] * CoefficientContexts + context) * CostStride + EndCost];
        }
        return (error << ErrorShift) + _rateWeight * rate;
    }

    /// <summary>
    /// Chooses for each coefficient between the nearest level and the one below it, and where the block ends, so that
    /// error and rate together cost least. Writes signed levels in zigzag order and returns whether any is not zero.
    /// </summary>
    private bool QuantizeBlock(int[] coefficients, int at, int blockType, int first, int context, in Quantizer quantizer,
        long weight, int errorShift, short[] levels, int levelsAt, out long cost) {
        Array.Clear(levels, levelsAt, CoefficientsPerBlock);
        int remaining = MeasureBlock(coefficients, at, first, quantizer, out int significant);
        int[] costs = _tokenCosts;
        int typeAt = blockType * CoefficientBands * CoefficientContexts * CostStride;
        int rowA = typeAt + (CoefficientBand[first] * CoefficientContexts + context) * CostStride, rowB = 0;
        cost = ((long)remaining << errorShift) + weight * costs[rowA + EndCost];
        if (significant == 0) return false;
        int last = CoefficientsPerBlock - 1;
        while ((significant >> ZigZag[last] & 1) == 0) last--;

        // At most two paths reach each coefficient. A path is its cost so far, which includes going on unless it ended
        // on a zero, and the row of costs that its context selects.
        const long unreachable = long.MaxValue / 2;
        int[] magnitudes = _magnitudes, pathLevels = _pathLevels, pathSources = _pathSources;
        long pathA = weight * costs[rowA + ContinueCost], pathB = unreachable;
        int bestEnd = -1;
        for (int index = first; index <= last; index++) {
            int step = index == 0 ? quantizer.Dc : quantizer.Ac;
            int magnitude = magnitudes[ZigZag[index]];
            remaining -= magnitude * magnitude;
            int level = Math.Min(MaximumLevel, (int)(((long)magnitude * (index == 0 ? quantizer.InverseDc : quantizer.InverseAc) +
                (1 << Quantizer.InverseBits - 1)) >> Quantizer.InverseBits));
            long nextA = unreachable, nextB = unreachable;
            int nextRow = typeAt + CoefficientBand[index + 1] * CoefficientContexts * CostStride, nextRowA = nextRow, nextRowB = nextRow;
            for (int path = 0; path < 2 && level >= path; path++) {
                int candidate = level - path;
                int token = LevelTokens[candidate], difference = magnitude - candidate * step;
                long fromA = pathA + weight * costs[rowA + token], fromB = pathB + weight * costs[rowB + token];
                pathLevels[2 * index + path] = candidate;
                pathSources[2 * index + path] = fromB < fromA ? 1 : 0;
                long total = Math.Min(fromA, fromB) + weight * LevelExtraCosts[candidate] + ((long)(difference * difference) << errorShift);
                int row = nextRow;
                if (candidate != 0) {
                    row += (candidate > 1 ? 2 : 1) * CostStride;
                    long ended = total + ((long)remaining << errorShift);
                    if (index < CoefficientsPerBlock - 1) {
                        ended += weight * costs[row + EndCost];
                        total += weight * costs[row + ContinueCost];
                    }
                    if (ended < cost) {
                        cost = ended;
                        bestEnd = 2 * index + path;
                    }
                }
                if (path == 0) {
                    nextA = total;
                    nextRowA = row;
                } else {
                    nextB = total;
                    nextRowB = row;
                }
            }
            pathA = nextA;
            pathB = nextB;
            rowA = nextRowA;
            rowB = nextRowB;
        }
        if (bestEnd < 0) return false;
        for (int index = bestEnd >> 1, path = bestEnd & 1; index >= first; index--) {
            int level = pathLevels[2 * index + path];
            levels[levelsAt + index] = (short)(coefficients[at + ZigZag[index]] < 0 ? -level : level);
            path = pathSources[2 * index + path];
        }
        return true;
    }

    /// <summary>
    /// Returns the sum of squares of the coefficients and keeps their magnitudes. The bits of <paramref name="significant"/>
    /// mark those that round to a level other than zero.
    /// </summary>
    private int MeasureBlock(int[] coefficients, int at, int first, in Quantizer quantizer, out int significant) {
        int[] magnitudes = _magnitudes;
        int energy = 0;
        significant = 0;
#if NET10_0_OR_GREATER
        if (Vector128.IsHardwareAccelerated) {
            Vector128<int> sum = default, threshold = Vector128.Create((quantizer.Ac + 1) >> 1);
            for (int row = 0; row < CoefficientsPerBlock; row += 4) {
                Vector128<int> magnitude = Vector128.Abs(Vector128.Create(coefficients.AsSpan(at + row, 4)));
                Vector128<int> rowThreshold = threshold;
                if (row == 0) {
                    rowThreshold = threshold.WithElement(0, (quantizer.Dc + 1) >> 1);
                    if (first > 0) magnitude = magnitude.WithElement(0, 0);
                }
                magnitude.CopyTo(magnitudes, row);
                sum += magnitude * magnitude;
                significant |= (int)Vector128.GreaterThanOrEqual(magnitude, rowThreshold).ExtractMostSignificantBits() << row;
            }
            return Vector128.Sum(sum);
        }
#endif
        for (int index = first; index < CoefficientsPerBlock; index++) {
            int magnitude = Math.Abs(coefficients[at + index]);
            magnitudes[index] = magnitude;
            energy += magnitude * magnitude;
            if (2 * magnitude >= (index == 0 ? quantizer.Dc : quantizer.Ac)) significant |= 1 << index;
        }
        return energy;
    }

    private static byte ClampToByte(int value) => (uint)value <= 255 ? (byte)value : value < 0 ? (byte)0 : (byte)255;
}
