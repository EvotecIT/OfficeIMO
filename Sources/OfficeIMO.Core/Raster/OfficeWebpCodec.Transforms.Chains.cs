#if NET8_0_OR_GREATER
using System.Runtime.CompilerServices;
using System.Runtime.InteropServices;
using System.Runtime.Intrinsics;
using System.Runtime.Intrinsics.Arm;
using System.Runtime.Intrinsics.X86;

namespace OfficeIMO.Drawing;

internal static partial class OfficeWebpCodec {
    /// <summary>The neighbours of four pixels that are known before any of the four is restored.</summary>
    private readonly ref struct Vp8lKnownPixels {
        internal Vp8lKnownPixels(Vector128<byte> residual, Vector128<byte> top, Vector128<byte> topLeft, Vector128<byte> topRight) {
            Residual = residual;
            Top = top;
            TopLeft = topLeft;
            TopRight = topRight;
        }

        internal Vector128<byte> Residual { get; }
        internal Vector128<byte> Top { get; }
        internal Vector128<byte> TopLeft { get; }
        internal Vector128<byte> TopRight { get; }
    }

    /// <summary>
    /// A predictor that reads the pixel just restored. <see cref="Prepare"/> does everything that does not depend on
    /// that pixel for four pixels at once; <see cref="Restore"/> is the short chain that has to run pixel by pixel and
    /// uses only the first four bytes of its operands.
    /// </summary>
    private interface IVp8lChain {
        static abstract void Prepare(in Vp8lKnownPixels known, out Vector128<byte> first, out Vector128<byte> second,
            out Vector128<byte> third, out Vector128<byte> fourth);

        static abstract Vector128<byte> Restore(Vector128<byte> left, Vector128<byte> first, Vector128<byte> second,
            Vector128<byte> third, Vector128<byte> fourth);
    }

    // Per-byte floor((first + second) / 2).
    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    private static Vector128<byte> HalveSum(Vector128<byte> first, Vector128<byte> second) {
        if (AdvSimd.IsSupported) return AdvSimd.FusedAddHalving(first, second);
        // PAVGB rounds up; the lowest bit of the difference is what it added.
        if (Sse2.IsSupported) return Sse2.Average(first, second) - ((first ^ second) & Vector128<byte>.One);
        return AverageArgb(first.AsUInt32(), second.AsUInt32()).AsByte();
    }

    private readonly struct Vp8lChain5 : IVp8lChain {
        [MethodImpl(MethodImplOptions.AggressiveInlining)]
        public static void Prepare(in Vp8lKnownPixels known, out Vector128<byte> first, out Vector128<byte> second,
            out Vector128<byte> third, out Vector128<byte> fourth) {
            first = known.TopRight;
            second = known.Top;
            third = fourth = known.Residual;
        }

        [MethodImpl(MethodImplOptions.AggressiveInlining)]
        public static Vector128<byte> Restore(Vector128<byte> left, Vector128<byte> first, Vector128<byte> second,
            Vector128<byte> third, Vector128<byte> fourth) => HalveSum(HalveSum(left, first), second) + third;
    }

    private readonly struct Vp8lChain6 : IVp8lChain {
        [MethodImpl(MethodImplOptions.AggressiveInlining)]
        public static void Prepare(in Vp8lKnownPixels known, out Vector128<byte> first, out Vector128<byte> second,
            out Vector128<byte> third, out Vector128<byte> fourth) {
            first = known.TopLeft;
            second = third = fourth = known.Residual;
        }

        [MethodImpl(MethodImplOptions.AggressiveInlining)]
        public static Vector128<byte> Restore(Vector128<byte> left, Vector128<byte> first, Vector128<byte> second,
            Vector128<byte> third, Vector128<byte> fourth) => HalveSum(left, first) + second;
    }

    private readonly struct Vp8lChain7 : IVp8lChain {
        [MethodImpl(MethodImplOptions.AggressiveInlining)]
        public static void Prepare(in Vp8lKnownPixels known, out Vector128<byte> first, out Vector128<byte> second,
            out Vector128<byte> third, out Vector128<byte> fourth) {
            first = known.Top;
            second = third = fourth = known.Residual;
        }

        [MethodImpl(MethodImplOptions.AggressiveInlining)]
        public static Vector128<byte> Restore(Vector128<byte> left, Vector128<byte> first, Vector128<byte> second,
            Vector128<byte> third, Vector128<byte> fourth) => HalveSum(left, first) + second;
    }

    private readonly struct Vp8lChain10 : IVp8lChain {
        [MethodImpl(MethodImplOptions.AggressiveInlining)]
        public static void Prepare(in Vp8lKnownPixels known, out Vector128<byte> first, out Vector128<byte> second,
            out Vector128<byte> third, out Vector128<byte> fourth) {
            first = known.TopLeft;
            second = HalveSum(known.Top, known.TopRight);
            third = fourth = known.Residual;
        }

        [MethodImpl(MethodImplOptions.AggressiveInlining)]
        public static Vector128<byte> Restore(Vector128<byte> left, Vector128<byte> first, Vector128<byte> second,
            Vector128<byte> third, Vector128<byte> fourth) => HalveSum(HalveSum(left, first), second) + third;
    }

    /// <summary>Select: the left pixel when the top pixel is closer to the top-left one than the left pixel is.</summary>
    private readonly struct Vp8lChain11 : IVp8lChain {
        [MethodImpl(MethodImplOptions.AggressiveInlining)]
        public static void Prepare(in Vp8lKnownPixels known, out Vector128<byte> first, out Vector128<byte> second,
            out Vector128<byte> third, out Vector128<byte> fourth) {
            first = known.TopLeft;
            second = ChannelDistance(known.Top.AsUInt32(), known.TopLeft.AsUInt32()).AsByte();
            third = known.Residual;
            fourth = known.Top + known.Residual;
        }

        [MethodImpl(MethodImplOptions.AggressiveInlining)]
        public static Vector128<byte> Restore(Vector128<byte> left, Vector128<byte> first, Vector128<byte> second,
            Vector128<byte> third, Vector128<byte> fourth) {
            Vector128<int> distance;
            if (Dp.IsSupported) {
                distance = Dp.DotProduct(Vector128<uint>.Zero, AdvSimd.AbsoluteDifference(left, first), Vector128<byte>.One).AsInt32();
            } else if (Sse2.IsSupported) {
                // The sums cover eight bytes; pairing each pixel with zeros keeps the other lanes out.
                distance = Sse2.SumAbsoluteDifferences(Sse2.UnpackLow(left.AsUInt32(), Vector128<uint>.Zero).AsByte(),
                    Sse2.UnpackLow(first.AsUInt32(), Vector128<uint>.Zero).AsByte()).AsInt32();
            } else {
                distance = ChannelDistance(left.AsUInt32(), first.AsUInt32());
            }
            return Vector128.ConditionalSelect(Vector128.LessThan(second.AsInt32(), distance).AsByte(), left + third, fourth);
        }
    }

    /// <summary>
    /// Gradient: left + top - top-left, clamped. With d = top - top-left, clamping left + d to a byte equals clamping
    /// left to [-d, 255 - d] and adding d, so d joins the residual ahead of the chain.
    /// </summary>
    private readonly struct Vp8lChain12 : IVp8lChain {
        [MethodImpl(MethodImplOptions.AggressiveInlining)]
        public static void Prepare(in Vp8lKnownPixels known, out Vector128<byte> first, out Vector128<byte> second,
            out Vector128<byte> third, out Vector128<byte> fourth) {
            Vector128<byte> larger = Vector128.Max(known.Top, known.TopLeft);
            first = ~(larger - known.TopLeft);
            second = larger - known.Top;
            third = fourth = known.Top - known.TopLeft + known.Residual;
        }

        [MethodImpl(MethodImplOptions.AggressiveInlining)]
        public static Vector128<byte> Restore(Vector128<byte> left, Vector128<byte> first, Vector128<byte> second,
            Vector128<byte> third, Vector128<byte> fourth) => Vector128.Max(Vector128.Min(left, first), second) + third;
    }

    /// <summary>Restores a run whose predictor needs the pixel to the left, starting right after <paramref name="start"/> - 1.</summary>
    [MethodImpl(MethodImplOptions.AggressiveOptimization)]
    private static int RestoreVp8lChain<TChain>(Span<uint> p, int start, int end, int width) where TChain : struct, IVp8lChain {
        int count = end - start;
        // One slice covers the row above, with its top-right pixel, and the run, so every read below is inside it.
        Span<uint> window = p.Slice(start - width - 1, count + width + 1);
        ref uint above = ref Unsafe.Add(ref MemoryMarshal.GetReference(window), 1);
        ref uint current = ref Unsafe.Add(ref above, width);
        Vector128<byte> left = Vector128.CreateScalarUnsafe(Unsafe.Subtract(ref current, 1)).AsByte();
        int index = 0;
        for (; index <= count - 4; index += 4) {
            var known = new Vp8lKnownPixels(
                Vector128.LoadUnsafe(ref Unsafe.Add(ref current, index)).AsByte(),
                Vector128.LoadUnsafe(ref Unsafe.Add(ref above, index)).AsByte(),
                Vector128.LoadUnsafe(ref Unsafe.Add(ref above, index - 1)).AsByte(),
                Vector128.LoadUnsafe(ref Unsafe.Add(ref above, index + 1)).AsByte());
            TChain.Prepare(known, out Vector128<byte> first, out Vector128<byte> second, out Vector128<byte> third, out Vector128<byte> fourth);
            left = TChain.Restore(left, first, second, third, fourth);
            Unsafe.Add(ref current, index) = left.AsUInt32().ToScalar();
            left = TChain.Restore(left, Pixel1(first), Pixel1(second), Pixel1(third), Pixel1(fourth));
            Unsafe.Add(ref current, index + 1) = left.AsUInt32().ToScalar();
            left = TChain.Restore(left, Pixel2(first), Pixel2(second), Pixel2(third), Pixel2(fourth));
            Unsafe.Add(ref current, index + 2) = left.AsUInt32().ToScalar();
            left = TChain.Restore(left, Pixel3(first), Pixel3(second), Pixel3(third), Pixel3(fourth));
            Unsafe.Add(ref current, index + 3) = left.AsUInt32().ToScalar();
        }
        return start + index;
    }

    /// <summary>
    /// Restores a run in two rows at once. A row alone is one long chain of dependent steps; two chains side by side
    /// take hardly longer than one. The upper row runs four pixels ahead, enough for the top-right pixel of the lower
    /// one, and its results stay in registers for the lower row. The caller has restored the first four pixels of the
    /// upper row. Returns how many pixels of the lower row are done; the upper row is done four pixels further.
    /// </summary>
    [MethodImpl(MethodImplOptions.AggressiveOptimization)]
    private static int RestoreVp8lChainPair<TChain>(Span<uint> p, int start, int count, int width) where TChain : struct, IVp8lChain {
        // One slice covers the row above and both runs, so every read and write below is inside it.
        Span<uint> window = p.Slice(start - width - 1, 2 * width + count + 1);
        ref uint above = ref Unsafe.Add(ref MemoryMarshal.GetReference(window), 1);
        ref uint upper = ref Unsafe.Add(ref above, width);
        ref uint lower = ref Unsafe.Add(ref upper, width);
        Vector128<byte> before = Vector128.Create(Unsafe.Subtract(ref upper, 1)).AsByte();
        Vector128<byte> done = Vector128.LoadUnsafe(ref upper).AsByte();
        Vector128<byte> left = Pixel3(done);
        Vector128<byte> lowerLeft = Vector128.CreateScalarUnsafe(Unsafe.Subtract(ref lower, 1)).AsByte();
        int index = 0;
        for (; index <= count - 8; index += 4) {
            var known = new Vp8lKnownPixels(
                Vector128.LoadUnsafe(ref Unsafe.Add(ref upper, index + 4)).AsByte(),
                Vector128.LoadUnsafe(ref Unsafe.Add(ref above, index + 4)).AsByte(),
                Vector128.LoadUnsafe(ref Unsafe.Add(ref above, index + 3)).AsByte(),
                Vector128.LoadUnsafe(ref Unsafe.Add(ref above, index + 5)).AsByte());
            TChain.Prepare(known, out Vector128<byte> first, out Vector128<byte> second, out Vector128<byte> third, out Vector128<byte> fourth);
            Vector128<byte> one = TChain.Restore(left, first, second, third, fourth);
            var lowerKnown = new Vp8lKnownPixels(Vector128.LoadUnsafe(ref Unsafe.Add(ref lower, index)).AsByte(),
                done, LastThenThree(before, done), ThreeThenFirst(done, one));
            TChain.Prepare(lowerKnown, out Vector128<byte> lowerFirst, out Vector128<byte> lowerSecond,
                out Vector128<byte> lowerThird, out Vector128<byte> lowerFourth);
            Vector128<byte> lowerOne = TChain.Restore(lowerLeft, lowerFirst, lowerSecond, lowerThird, lowerFourth);
            Vector128<byte> two = TChain.Restore(one, Pixel1(first), Pixel1(second), Pixel1(third), Pixel1(fourth));
            Vector128<byte> lowerTwo = TChain.Restore(lowerOne, Pixel1(lowerFirst), Pixel1(lowerSecond), Pixel1(lowerThird), Pixel1(lowerFourth));
            Vector128<byte> three = TChain.Restore(two, Pixel2(first), Pixel2(second), Pixel2(third), Pixel2(fourth));
            Vector128<byte> lowerThree = TChain.Restore(lowerTwo, Pixel2(lowerFirst), Pixel2(lowerSecond), Pixel2(lowerThird), Pixel2(lowerFourth));
            left = TChain.Restore(three, Pixel3(first), Pixel3(second), Pixel3(third), Pixel3(fourth));
            lowerLeft = TChain.Restore(lowerThree, Pixel3(lowerFirst), Pixel3(lowerSecond), Pixel3(lowerThird), Pixel3(lowerFourth));
            before = done;
            done = Join(one, two, three, left);
            done.AsUInt32().StoreUnsafe(ref Unsafe.Add(ref upper, index + 4));
            Join(lowerOne, lowerTwo, lowerThree, lowerLeft).AsUInt32().StoreUnsafe(ref Unsafe.Add(ref lower, index));
        }
        return index;
    }

    // The last pixel of one vector and the first three of the next: the pixels up and left.
    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    private static Vector128<byte> LastThenThree(Vector128<byte> pixels, Vector128<byte> next) {
        if (AdvSimd.IsSupported) return AdvSimd.ExtractVector128(pixels, next, 12);
        return Vector128.Shuffle(pixels.AsUInt32(), Vector128.Create(3U, 4, 4, 4)).AsByte() |
            Vector128.Shuffle(next.AsUInt32(), Vector128.Create(4U, 0, 1, 2)).AsByte();
    }

    // The last three pixels of one vector and the first of the next: the pixels up and right.
    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    private static Vector128<byte> ThreeThenFirst(Vector128<byte> pixels, Vector128<byte> next) {
        if (AdvSimd.IsSupported) return AdvSimd.ExtractVector128(pixels, next, 4);
        return Vector128.Shuffle(pixels.AsUInt32(), Vector128.Create(1U, 2, 3, 4)).AsByte() |
            Vector128.Shuffle(next.AsUInt32(), Vector128.Create(4U, 4, 4, 0)).AsByte();
    }

    // The first pixel of each of four vectors.
    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    private static Vector128<byte> Join(Vector128<byte> one, Vector128<byte> two, Vector128<byte> three, Vector128<byte> four) {
        if (AdvSimd.Arm64.IsSupported) {
            return AdvSimd.Arm64.ZipLow(AdvSimd.Arm64.ZipLow(one.AsUInt32(), two.AsUInt32()).AsUInt64(),
                AdvSimd.Arm64.ZipLow(three.AsUInt32(), four.AsUInt32()).AsUInt64()).AsByte();
        }
        if (Sse2.IsSupported) {
            return Sse2.UnpackLow(Sse2.UnpackLow(one.AsUInt32(), two.AsUInt32()).AsUInt64(),
                Sse2.UnpackLow(three.AsUInt32(), four.AsUInt32()).AsUInt64()).AsByte();
        }
        return Vector128.Create(one.AsUInt32().ToScalar(), two.AsUInt32().ToScalar(), three.AsUInt32().ToScalar(), four.AsUInt32().ToScalar()).AsByte();
    }

    // The second, third and fourth pixel of a vector, moved to its start.
    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    private static Vector128<byte> Pixel1(Vector128<byte> pixels) => AdvSimd.IsSupported
        ? AdvSimd.DuplicateSelectedScalarToVector128(pixels.AsUInt32(), 1).AsByte()
        : Vector128.Shuffle(pixels.AsUInt32(), Vector128.Create(1U, 1, 1, 1)).AsByte();

    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    private static Vector128<byte> Pixel2(Vector128<byte> pixels) => AdvSimd.IsSupported
        ? AdvSimd.DuplicateSelectedScalarToVector128(pixels.AsUInt32(), 2).AsByte()
        : Vector128.Shuffle(pixels.AsUInt32(), Vector128.Create(2U, 2, 2, 2)).AsByte();

    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    private static Vector128<byte> Pixel3(Vector128<byte> pixels) => AdvSimd.IsSupported
        ? AdvSimd.DuplicateSelectedScalarToVector128(pixels.AsUInt32(), 3).AsByte()
        : Vector128.Shuffle(pixels.AsUInt32(), Vector128.Create(3U, 3, 3, 3)).AsByte();

    /// <summary>Restores a run predicted by the left pixel as running sums of four; returns the first unprocessed index.</summary>
    private static int SumVp8lLeftRun(Span<uint> p, int start, int end) {
        if (!Vector128.IsHardwareAccelerated || end - start < 4) return start;
        ref uint current = ref MemoryMarshal.GetReference(p.Slice(start - 1, end - start + 1));
        Vector128<byte> carry = Vector128.Create(current).AsByte();
        int index = 1, count = end - start;
        for (; index <= count - 3; index += 4) {
            Vector128<byte> value = Vector128.LoadUnsafe(ref Unsafe.Add(ref current, index)).AsByte();
            // Shuffle writes zero for an index outside the vector, so these move pixels towards the end.
            value += Vector128.Shuffle(value.AsUInt32(), Vector128.Create(4U, 0, 1, 2)).AsByte();
            value += Vector128.Shuffle(value.AsUInt32(), Vector128.Create(4U, 4, 0, 1)).AsByte();
            value += carry;
            value.AsUInt32().StoreUnsafe(ref Unsafe.Add(ref current, index));
            carry = Vector128.Shuffle(value.AsUInt32(), Vector128.Create(3U)).AsByte();
        }
        return start + index - 1;
    }

    /// <summary>Restores the pixels of a run that depend on one another; returns the first unprocessed index.</summary>
    private static int RestoreVp8lChainRun(Span<uint> p, int mode, int start, int end, int width) {
        if (mode == 1) return SumVp8lLeftRun(p, start, end);
        if (!Vector128.IsHardwareAccelerated || end - start < 4) return start;
        return mode switch {
            5 => RestoreVp8lChain<Vp8lChain5>(p, start, end, width),
            6 => RestoreVp8lChain<Vp8lChain6>(p, start, end, width),
            7 => RestoreVp8lChain<Vp8lChain7>(p, start, end, width),
            10 => RestoreVp8lChain<Vp8lChain10>(p, start, end, width),
            11 => RestoreVp8lChain<Vp8lChain11>(p, start, end, width),
            12 => RestoreVp8lChain<Vp8lChain12>(p, start, end, width),
            _ => start
        };
    }

    /// <summary>Restores the start of a run in two rows; returns how many pixels of the lower row are done.</summary>
    private static int RestoreVp8lChainPairRun(Span<uint> p, int mode, int start, int count, int width) => mode switch {
        5 => RestoreVp8lChainPair<Vp8lChain5>(p, start, count, width),
        6 => RestoreVp8lChainPair<Vp8lChain6>(p, start, count, width),
        7 => RestoreVp8lChainPair<Vp8lChain7>(p, start, count, width),
        10 => RestoreVp8lChainPair<Vp8lChain10>(p, start, count, width),
        11 => RestoreVp8lChainPair<Vp8lChain11>(p, start, count, width),
        _ => RestoreVp8lChainPair<Vp8lChain12>(p, start, count, width)
    };

    /// <summary>
    /// Restores two rows that share their predictor modes. The lower row stays behind the upper one, because its last
    /// pixel in a block needs the first one the upper row restores in the next block.
    /// </summary>
    private static void ApplyVp8lPredictorRowPair(Span<uint> pixels, int width, int y, Vp8lTransform transform) {
        int upper = y * width;
        int lower = upper + width;
        pixels[upper] = AddArgb(pixels[upper], pixels[upper - width]);
        pixels[lower] = AddArgb(pixels[lower], pixels[upper]);
        int sizeBits = transform.SizeBits;
        ReadOnlySpan<uint> data = transform.Data.AsSpan((y >> sizeBits) * transform.Value, transform.Value);
        int lowerMode = 0;
        int lowerDone = 1;
        for (int x = 1; x < width;) {
            int end = Math.Min(width, ((x >> sizeBits) + 1) << sizeBits);
            int mode = (int)(data[x >> sizeBits] >> 8) & 255;
            bool paired = Vector128.IsHardwareAccelerated && end - x >= 8 && mode is 5 or 6 or 7 or 10 or 11 or 12;
            int upperDone = paired ? x + 4 : end;
            PredictVp8lRun(pixels, mode, upper + x, upper + upperDone, width);
            if (lowerDone < x) PredictVp8lRun(pixels, lowerMode, lower + lowerDone, lower + x, width);
            lowerDone = x;
            lowerMode = mode;
            if (paired) {
                int done = RestoreVp8lChainPairRun(pixels, mode, upper + x, end - x, width);
                lowerDone += done;
                upperDone += done;
                if (upperDone < end) PredictVp8lRun(pixels, mode, upper + upperDone, upper + end, width);
            }
            x = end;
        }
        if (lowerDone < width) PredictVp8lRun(pixels, lowerMode, lower + lowerDone, lower + width, width);
    }
}
#endif
