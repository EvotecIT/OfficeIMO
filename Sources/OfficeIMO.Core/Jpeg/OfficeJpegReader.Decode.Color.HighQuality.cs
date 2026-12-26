namespace OfficeIMO.Drawing;

internal static partial class OfficeJpegReader {
    // Row-oriented form of the eight-bit SampleYccToRgb path for full-resolution luma
    // and chroma subsampled by one or two in each direction. Interpolated chroma is an
    // exact multiple of 1/16 there, so it is carried as an integer in sixteenths and the
    // floating-point terms come from tables holding the same IEEE products the per-pixel
    // path computes. Output is identical to SampleYccToRgb for every pixel.
    private static bool TryComposeYccHighQuality8(
        byte[] output,
        int width,
        int height,
        BaselineComponentState luma,
        BaselineComponentState cb,
        BaselineComponentState cr,
        int maximumHorizontalSampling,
        int maximumVerticalSampling,
        bool outputRgba,
        long availableBytes,
        CancellationToken cancellationToken) {
        if (GetChromaAxisBytes(width, height) > availableBytes) return false;
        if (luma.WideBuffer != null || cb.WideBuffer != null || cr.WideBuffer != null) return false;
        if (luma.Component.H != maximumHorizontalSampling || luma.Component.V != maximumVerticalSampling) return false;
        if (!TryCreateChromaAxis(cb.Component.H, maximumHorizontalSampling, width, interpolate: true, out ChromaAxis cbColumns) ||
            !TryCreateChromaAxis(cr.Component.H, maximumHorizontalSampling, width, interpolate: true, out ChromaAxis crColumns) ||
            !TryCreateChromaAxis(cb.Component.V, maximumVerticalSampling, height, interpolate: true, out ChromaAxis cbRows) ||
            !TryCreateChromaAxis(cr.Component.V, maximumVerticalSampling, height, interpolate: true, out ChromaAxis crRows)) {
            return false;
        }

        var job = new YccHighQualityJob(output, width, luma, cb, cr, cbColumns, crColumns, cbRows, crRows, outputRgba);
        if ((long)width * height >= 262_144 && height >= 16 && Environment.ProcessorCount > 1) {
            Parallel.For(0, height, new ParallelOptions {
                CancellationToken = cancellationToken,
                MaxDegreeOfParallelism = Math.Min(8, Environment.ProcessorCount)
            }, job.ComposeRow);
        } else {
            for (int y = 0; y < height; y++) {
                cancellationToken.ThrowIfCancellationRequested();
                job.ComposeRow(y);
            }
        }
        return true;
    }

    private sealed class YccHighQualityJob {
        private readonly byte[] _output;
        private readonly int _width;
        private readonly BaselineComponentState _luma;
        private readonly BaselineComponentState _cb;
        private readonly BaselineComponentState _cr;
        private readonly ChromaAxis _cbColumns;
        private readonly ChromaAxis _crColumns;
        private readonly ChromaAxis _cbRows;
        private readonly ChromaAxis _crRows;
        private readonly bool _outputRgba;

        public YccHighQualityJob(byte[] output, int width,
            BaselineComponentState luma, BaselineComponentState cb, BaselineComponentState cr,
            ChromaAxis cbColumns, ChromaAxis crColumns, ChromaAxis cbRows, ChromaAxis crRows, bool outputRgba) {
            _output = output;
            _width = width;
            _luma = luma;
            _cb = cb;
            _cr = cr;
            _cbColumns = cbColumns;
            _crColumns = crColumns;
            _cbRows = cbRows;
            _crRows = crRows;
            _outputRgba = outputRgba;
        }

        public void ComposeRow(int y) =>
            ComposeYccRow(_output, y * _width * (_outputRgba ? 4 : 3), _width, _outputRgba,
                _luma.Buffer, y * _luma.Stride,
                new ChromaRows(_cb.Buffer, _cbRows.First[y] * _cb.Stride, _cb.Buffer, _cbRows.Second[y] * _cb.Stride, _cbRows.Weight[y], _cbColumns),
                new ChromaRows(_cr.Buffer, _crRows.First[y] * _cr.Stride, _cr.Buffer, _crRows.Second[y] * _cr.Stride, _crRows.Weight[y], _crColumns));
    }

    // Two chroma rows (possibly in different band buffers) and the bilinear weights that
    // place one output row between them.
    private readonly struct ChromaRows {
        public readonly byte[] TopSamples;
        public readonly int Top;
        public readonly byte[] BottomSamples;
        public readonly int Bottom;
        public readonly int RowWeight;
        public readonly ChromaAxis Columns;

        public ChromaRows(byte[] topSamples, int top, byte[] bottomSamples, int bottom, int rowWeight, ChromaAxis columns) {
            TopSamples = topSamples;
            Top = top;
            BottomSamples = bottomSamples;
            Bottom = bottom;
            RowWeight = rowWeight;
            Columns = columns;
        }

        // Chroma in sixteenths for output column x.
        public int Interpolate(int x) =>
            Interpolate16(TopSamples, Top, BottomSamples, Bottom, Columns.First[x], Columns.Second[x], Columns.Weight[x], RowWeight);
    }

    // Converts one output row. The vector form covers the interior of RGBA rows; the
    // pixels it leaves are converted here one at a time.
    private static void ComposeYccRow(byte[] output, int target, int width, bool outputRgba,
        byte[] luma, int lumaRow, in ChromaRows cb, in ChromaRows cr) {
        int vectorStart = 0;
        int vectorEnd = 0;
#if NET8_0_OR_GREATER
        if (outputRgba) ComposeYccRowVector(output, target, width, luma, lumaRow, cb, cr, out vectorStart, out vectorEnd);
#endif
        ComposeYccPixels(output, target, outputRgba, luma, lumaRow, cb, cr, 0, vectorStart);
        ComposeYccPixels(output, target, outputRgba, luma, lumaRow, cb, cr, vectorEnd, width);
    }

    private static void ComposeYccPixels(byte[] output, int rowTarget, bool outputRgba,
        byte[] luma, int lumaRow, in ChromaRows cb, in ChromaRows cr, int start, int end) {
        int[] redOffsets = YccHighQualityTables.RedOffset;
        int[] blueOffsets = YccHighQualityTables.BlueOffset;
        int[] greenCbFixed = YccHighQualityTables.GreenCbFixed;
        int[] greenCrFixed = YccHighQualityTables.GreenCrFixed;
        int pixelBytes = outputRgba ? 4 : 3;

        for (int x = start, target = rowTarget + start * pixelBytes; x < end; x++, target += pixelBytes) {
            int cb16 = cb.Interpolate(x);
            int cr16 = cr.Interpolate(x);
            int lumaSample = luma[lumaRow + x];
            if (((cb16 | cr16) & 15) == 0) {
                int cbSample = cb16 >> 4;
                int crSample = cr16 >> 4;
                output[target] = ClampToByte(lumaSample + CrToR[crSample]);
                output[target + 1] = ClampToByte(lumaSample + ((CbToG[cbSample] + CrToG[crSample]) >> 16));
                output[target + 2] = ClampToByte(lumaSample + CbToB[cbSample]);
            } else {
                output[target] = ClampToByte(lumaSample + redOffsets[cr16]);
                int green = (lumaSample << YccHighQualityTables.GreenFractionBits) - greenCbFixed[cb16] - greenCrFixed[cr16] +
                    (1 << (YccHighQualityTables.GreenFractionBits - 1));
                int fraction = green & YccHighQualityTables.GreenFractionMask;
                output[target + 1] = (uint)(fraction - YccHighQualityTables.GreenTieMargin) <=
                    (uint)(YccHighQualityTables.GreenFractionMask - 2 * YccHighQualityTables.GreenTieMargin)
                    ? ClampToByte(green >> YccHighQualityTables.GreenFractionBits)
                    : RoundColorSample(lumaSample - YccHighQualityTables.GreenCb[cb16] - YccHighQualityTables.GreenCr[cr16]);
                output[target + 2] = ClampToByte(lumaSample + blueOffsets[cb16]);
            }
            if (pixelBytes == 4) output[target + 3] = byte.MaxValue;
        }
    }

    // Bilinear chroma in sixteenths: quarter weights in each direction.
    private static int Interpolate16(byte[] topSamples, int topRow, byte[] bottomSamples, int bottomRow,
        int firstColumn, int secondColumn, int columnWeight, int rowWeight) {
        int topLeft = topSamples[topRow + firstColumn];
        int top = (topLeft << 2) + (topSamples[topRow + secondColumn] - topLeft) * columnWeight;
        int bottomLeft = bottomSamples[bottomRow + firstColumn];
        int bottom = (bottomLeft << 2) + (bottomSamples[bottomRow + secondColumn] - bottomLeft) * columnWeight;
        return (top << 2) + (bottom - top) * rowWeight;
    }

    // Same as ProjectColorSample for the bounded values produced here: truncation equals
    // Math.Floor for non-negative sums, and every negative sum clamps to zero either way.
    private static byte RoundColorSample(double value) {
        int rounded = (int)(value + .5D);
        if (rounded <= 0) return 0;
        if (rounded >= 255) return 255;
        return (byte)rounded;
    }

    // Column and row axes for both chroma components: three int entries each, plus
    // array headers. Paths that need them reserve this from the decode budget.
    private static long GetChromaAxisBytes(int width, int height) =>
        ((long)width + height) * 2L * 3L * sizeof(int) + 12L * 24L;

    private sealed class ChromaAxis {
        public int[] First = Array.Empty<int>();
        public int[] Second = Array.Empty<int>();
        // Weight of the second sample in quarters.
        public int[] Weight = Array.Empty<int>();
        // Output samples per component sample (1 or 2), or 0 for samples repeated without interpolation, and the component samples in use.
        public int Step;
        public int ComponentLength;
    }

    // Mirrors SampleComponentBilinear's coordinate mapping and edge replication for one axis.
    // Without interpolation every pixel takes the sample that covers it, for any sampling ratio.
    private static bool TryCreateChromaAxis(int sampling, int maximumSampling, int imageLength, bool interpolate, out ChromaAxis axis) {
        axis = new ChromaAxis();
        if (!interpolate && sampling != maximumSampling) {
            axis.First = new int[imageLength];
            for (int i = 0; i < imageLength; i++) axis.First[i] = i * sampling / maximumSampling;
            axis.Second = axis.First;
            axis.Weight = new int[imageLength];
            return true;
        }
        if (sampling != maximumSampling && sampling * 2 != maximumSampling) return false;
        var first = new int[imageLength];
        var second = new int[imageLength];
        var weight = new int[imageLength];
        if (sampling == maximumSampling) {
            for (int i = 0; i < imageLength; i++) {
                first[i] = i;
                second[i] = i;
            }
        } else {
            int componentLength = (imageLength * sampling + maximumSampling - 1) / maximumSampling;
            for (int i = 0; i < imageLength; i++) {
                double position = (i + 0.5) * sampling / maximumSampling - 0.5;
                int lower = (int)Math.Floor(position);
                int upper = lower + 1;
                if (lower < 0) lower = 0;
                if (upper >= componentLength) upper = componentLength - 1;
                first[i] = lower;
                second[i] = upper;
                // Equal samples make the fraction irrelevant, including the negative
                // fraction left by clamping the leading edge.
                weight[i] = lower == upper ? 0 : (int)((position - lower) * 4);
            }
        }
        axis.First = first;
        axis.Second = second;
        axis.Weight = weight;
        axis.Step = maximumSampling / sampling;
        axis.ComponentLength = (imageLength * sampling + maximumSampling - 1) / maximumSampling;
        return true;
    }

    // The double terms are the products the per-pixel path computes. Red and blue round to
    // the same byte as luma + term for every luma, so they are kept as integer offsets.
    // Green subtracts two terms; its fixed-point sum is exact except within a few units
    // of a rounding tie, where the double expression is evaluated instead. Both forms
    // were checked against the double path for every luma and chroma pair.
    private static class YccHighQualityTables {
        private const int Length = 255 * 16 + 1;
        public const int GreenFractionBits = 22;
        public const int GreenFractionMask = (1 << GreenFractionBits) - 1;
        public const int GreenTieMargin = 4;
        public static readonly double[] GreenCb = Create(.344136286D);
        public static readonly double[] GreenCr = Create(.714136286D);
        public static readonly int[] RedOffset = CreateOffsets(Create(1.402D));
        public static readonly int[] BlueOffset = CreateOffsets(Create(1.772D));
        public static readonly int[] GreenCbFixed = CreateFixed(GreenCb);
        public static readonly int[] GreenCrFixed = CreateFixed(GreenCr);

        private static double[] Create(double factor) {
            var table = new double[Length];
            for (int i = 0; i < table.Length; i++) {
                double centered = i / 16D;
                centered -= 128;
                table[i] = factor * centered;
            }
            return table;
        }

        private static int[] CreateOffsets(double[] terms) {
            var offsets = new int[terms.Length];
            for (int i = 0; i < terms.Length; i++) offsets[i] = (int)Math.Floor(terms[i] + .5D);
            return offsets;
        }

        private static int[] CreateFixed(double[] terms) {
            var fixedTerms = new int[terms.Length];
            for (int i = 0; i < terms.Length; i++) fixedTerms[i] = (int)Math.Round(terms[i] * (1 << GreenFractionBits));
            return fixedTerms;
        }
    }
}
