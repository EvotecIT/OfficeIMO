#if NET8_0_OR_GREATER
using System.Runtime.Intrinsics.X86;
#endif

namespace OfficeIMO.Drawing;

internal static partial class OfficeJpegReader {
    private static byte[] ComposeRgba(
        JpegFrame frame,
        BaselineComponentState[] states,
        int? adobeTransform,
        bool highQualityChroma,
        long availableBytes,
        CancellationToken cancellationToken) {
        return ComposeColorComponents(
            frame,
            states,
            adobeTransform,
            requestedColorTransform: null,
            usePdfColorTransformDefault: false,
            highQualityChroma,
            outputRgba: true,
            availableBytes,
            cancellationToken,
            out _);
    }

    // Finds the components that hold cyan, magenta, yellow and black, or Y, Cb, Cr and black.
    private static void FindInkComponents(JpegFrame frame, bool isYcck, out int first, out int second, out int third, out int black) {
        if (!isYcck && Find('C', 'M', 'Y', 'K', out first, out second, out third, out black) ||
            Find(1, 2, 3, 4, out first, out second, out third, out black) ||
            isYcck && Find('C', 'M', 'Y', 'K', out first, out second, out third, out black)) return;
        (first, second, third, black) = (0, 1, 2, 3);

        bool Find(int id1, int id2, int id3, int id4, out int index1, out int index2, out int index3, out int index4) {
            index1 = FindComponentIndex(frame.Components, id1);
            index2 = FindComponentIndex(frame.Components, id2);
            index3 = FindComponentIndex(frame.Components, id3);
            index4 = FindComponentIndex(frame.Components, id4);
            return index1 >= 0 && index2 >= 0 && index3 >= 0 && index4 >= 0;
        }
    }

    private static bool UsesYccTransform(JpegFrame frame, int? adobeTransform, int? requestedColorTransform, bool usePdfColorTransformDefault) =>
        requestedColorTransform.HasValue
            ? requestedColorTransform.Value == 1
            : adobeTransform.HasValue
                ? adobeTransform.Value == 1
                : usePdfColorTransformDefault || !(FindComponentIndex(frame.Components, 'R') >= 0 &&
                    FindComponentIndex(frame.Components, 'G') >= 0 && FindComponentIndex(frame.Components, 'B') >= 0);

    // Finds the components that hold Y, Cb and Cr, or red, green and blue.
    private static void FindThreeComponents(JpegFrame frame, bool isYcc, out int first, out int second, out int third) {
        first = FindComponentIndex(frame.Components, isYcc ? 1 : 'R');
        second = FindComponentIndex(frame.Components, isYcc ? 2 : 'G');
        third = FindComponentIndex(frame.Components, isYcc ? 3 : 'B');
        if (first < 0 || second < 0 || third < 0) (first, second, third) = (0, 1, 2);
    }

    private static byte[] ComposeColorComponents(
        JpegFrame frame,
        BaselineComponentState[] states,
        int? adobeTransform,
        int? requestedColorTransform,
        bool usePdfColorTransformDefault,
        bool highQualityChroma,
        bool outputRgba,
        long availableBytes,
        CancellationToken cancellationToken,
        out int componentCount) {
        componentCount = frame.ComponentCount;
        if (componentCount < 1 || componentCount > 255) {
            throw new FormatException("Unsupported JPEG component count.");
        }
        if (outputRgba && componentCount is not (1 or 3 or 4)) {
            throw new FormatException("Unsupported JPEG component count.");
        }
        byte[] components = outputRgba
            ? OfficeRasterGuards.AllocateRgba32(frame.Width, frame.Height, JpegDimensionsLimitMessage)
            : new byte[checked(frame.Width * frame.Height * componentCount)];
        var maxH = frame.MaxH;
        var maxV = frame.MaxV;

        if (!outputRgba && (componentCount == 2 || componentCount > 4 && requestedColorTransform == 0)) {
            CopyRawComponents(frame, states, highQualityChroma, cancellationToken, components);
            return components;
        }

        if (componentCount == 2 || componentCount > 4) throw new FormatException("A raw component transform is required for this JPEG component count.");

        if (frame.ComponentCount == 4) {
            // PDF Decode arrays own polarity. APP14 still selects the color transform,
            // but only standalone/ICC-image callers need Adobe's inverted CMYK normalized.
            bool invertAdobe = adobeTransform.HasValue && (!usePdfColorTransformDefault || outputRgba);
            var isYcck = requestedColorTransform.HasValue
                ? requestedColorTransform.Value == 1
                : adobeTransform == 2;
            FindInkComponents(frame, isYcck, out int cIndex, out int mIndex, out int yIndex, out int kIndex);

            for (var y = 0; y < frame.Height; y++) {
                cancellationToken.ThrowIfCancellationRequested();
                for (var x = 0; x < frame.Width; x++) {
                    byte c;
                    byte m;
                    byte y0;
                    var kVal = SampleComponent(states, kIndex, x, y, maxH, maxV, 0, highQualityChroma, imageWidth: frame.Width, imageHeight: frame.Height);

                    if (isYcck) {
                        SampleYccToRgb(frame, states, cIndex, mIndex, yIndex, x, y,
                            highQualityChroma, out byte r, out byte g, out byte b);
                        if (invertAdobe) {
                            // YCCK conversion already complements the three native CMY
                            // samples. Adobe inversion cancels that complement; K still inverts.
                            c = r;
                            m = g;
                            y0 = b;
                            kVal = 255 - kVal;
                        } else {
                            c = (byte)(255 - r);
                            m = (byte)(255 - g);
                            y0 = (byte)(255 - b);
                        }
                    } else {
                        c = (byte)SampleComponent(states, cIndex, x, y, maxH, maxV, 0, highQualityChroma, imageWidth: frame.Width, imageHeight: frame.Height);
                        m = (byte)SampleComponent(states, mIndex, x, y, maxH, maxV, 0, highQualityChroma, imageWidth: frame.Width, imageHeight: frame.Height);
                        y0 = (byte)SampleComponent(states, yIndex, x, y, maxH, maxV, 0, highQualityChroma, imageWidth: frame.Width, imageHeight: frame.Height);
                        if (invertAdobe) {
                            c = (byte)(255 - c);
                            m = (byte)(255 - m);
                            y0 = (byte)(255 - y0);
                            kVal = 255 - kVal;
                        }
                    }

                    WriteCmykPixel(components, y * frame.Width + x, c, m, y0, (byte)kVal, outputRgba);
                }
            }

            return components;
        }

        if (frame.ComponentCount == 1) {
            var grayIndex = FindComponentIndex(frame.Components, 1);
            if (grayIndex < 0) grayIndex = 0;
            if (TryComposeGray8(components, frame.Width, frame.Height, states[grayIndex], maxH, maxV, outputRgba, cancellationToken)) {
                return components;
            }
            for (var y = 0; y < frame.Height; y++) {
                cancellationToken.ThrowIfCancellationRequested();
                for (var x = 0; x < frame.Width; x++) {
                    var v = SampleComponent(states, grayIndex, x, y, maxH, maxV, 0, highQualityChroma, imageWidth: frame.Width, imageHeight: frame.Height);
                    WriteGrayPixel(components, y * frame.Width + x, (byte)v, outputRgba);
                }
            }
            return components;
        }

        var rIndex = FindComponentIndex(frame.Components, (byte)'R');
        var gIndex = FindComponentIndex(frame.Components, (byte)'G');
        var bIndex = FindComponentIndex(frame.Components, (byte)'B');
        var hasRgbComponentIds = rIndex >= 0 && gIndex >= 0 && bIndex >= 0;
        bool transformToRgb = UsesYccTransform(frame, adobeTransform, requestedColorTransform, usePdfColorTransformDefault);

        var yIndex2 = FindComponentIndex(frame.Components, 1);
        var cbIndex = frame.ComponentCount > 1 ? FindComponentIndex(frame.Components, 2) : -1;
        var crIndex = frame.ComponentCount > 1 ? FindComponentIndex(frame.Components, 3) : -1;
        if (frame.ComponentCount == 3) {
            bool hasConventionalYccIds = yIndex2 >= 0 && cbIndex >= 0 && crIndex >= 0;
            if (!hasConventionalYccIds) {
                yIndex2 = 0;
                cbIndex = 1;
                crIndex = 2;
            }

            if (!highQualityChroma && (!transformToRgb || frame.Precision == 8)) {
                FindThreeComponents(frame, transformToRgb, out int firstIndex, out int secondIndex, out int thirdIndex);
                ComposeThreeComponentNearest(
                    components,
                    frame.Width,
                    frame.Height,
                    states[firstIndex],
                    states[secondIndex],
                    states[thirdIndex],
                    maxH,
                    maxV,
                    transformToRgb,
                    outputRgba,
                    cancellationToken);
                return components;
            }

            if (transformToRgb && highQualityChroma && frame.Precision == 8 &&
                TryComposeYccHighQuality8(
                    components,
                    frame.Width,
                    frame.Height,
                    states[yIndex2],
                    states[cbIndex],
                    states[crIndex],
                    maxH,
                    maxV,
                    outputRgba,
                    availableBytes,
                    cancellationToken)) {
                return components;
            }
        }

        for (var y = 0; y < frame.Height; y++) {
            cancellationToken.ThrowIfCancellationRequested();
            for (var x = 0; x < frame.Width; x++) {
                if (frame.ComponentCount == 3 && !transformToRgb) {
                    int firstIndex = hasRgbComponentIds ? rIndex : 0;
                    int secondIndex = hasRgbComponentIds ? gIndex : 1;
                    int thirdIndex = hasRgbComponentIds ? bIndex : 2;
                    WriteRgbPixel(
                        components,
                        y * frame.Width + x,
                        (byte)SampleComponent(states, firstIndex, x, y, maxH, maxV, 0, highQualityChroma, imageWidth: frame.Width, imageHeight: frame.Height),
                        (byte)SampleComponent(states, secondIndex, x, y, maxH, maxV, 0, highQualityChroma, imageWidth: frame.Width, imageHeight: frame.Height),
                        (byte)SampleComponent(states, thirdIndex, x, y, maxH, maxV, 0, highQualityChroma, imageWidth: frame.Width, imageHeight: frame.Height),
                        outputRgba);
                } else if (frame.ComponentCount == 3) {
                    SampleYccToRgb(frame, states, yIndex2, cbIndex, crIndex, x, y,
                        highQualityChroma, out byte r, out byte g, out byte b);
                    WriteRgbPixel(components, y * frame.Width + x, r, g, b, outputRgba);
                } else {
                    int p = (y * frame.Width + x) * componentCount;
                    for (int component = 0; component < componentCount; component++) {
                        components[p + component] = (byte)SampleComponent(
                            states,
                            component,
                            x,
                            y,
                            maxH,
                            maxV,
                            0,
                            highQualityChroma, imageWidth: frame.Width, imageHeight: frame.Height);
                    }
                }
            }
        }

        return components;
    }

    private static void ComposeThreeComponentNearest(
        byte[] output,
        int width,
        int height,
        BaselineComponentState first,
        BaselineComponentState second,
        BaselineComponentState third,
        int maximumHorizontalSampling,
        int maximumVerticalSampling,
        bool transformYccToRgb,
        bool outputRgba,
        CancellationToken cancellationToken) {
        if ((long)width * height >= 262_144 && height >= 16 && Environment.ProcessorCount > 1) {
            Parallel.For(0, height, new ParallelOptions {
                CancellationToken = cancellationToken,
                MaxDegreeOfParallelism = Math.Min(8, Environment.ProcessorCount)
            }, y => ComposeThreeComponentNearestRow(output, width, y, y, first, second, third,
                maximumHorizontalSampling, maximumVerticalSampling, transformYccToRgb, outputRgba, cancellationToken));
        } else {
            for (int y = 0; y < height; y++) {
                ComposeThreeComponentNearestRow(output, width, y, y, first, second, third,
                    maximumHorizontalSampling, maximumVerticalSampling, transformYccToRgb, outputRgba, cancellationToken);
            }
        }
    }

    private static void ComposeThreeComponentNearestRow(
        byte[] output, int width, int y, int outputRow,
        BaselineComponentState first, BaselineComponentState second, BaselineComponentState third,
        int maximumHorizontalSampling, int maximumVerticalSampling,
        bool transformYccToRgb, bool outputRgba, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        int firstRow = (y * first.Component.V / maximumVerticalSampling) * first.Stride;
        int secondRow = (y * second.Component.V / maximumVerticalSampling) * second.Stride;
        int thirdRow = (y * third.Component.V / maximumVerticalSampling) * third.Stride;
        int outputComponents = outputRgba ? 4 : 3;
        int target = outputRow * width * outputComponents;
        int firstX = 0;
        int secondX = 0;
        int thirdX = 0;
        int firstXAccumulator = 0;
        int secondXAccumulator = 0;
        int thirdXAccumulator = 0;
        int startX = 0;

        if (transformYccToRgb &&
            first.SampleMaximum == 255 && second.SampleMaximum == 255 && third.SampleMaximum == 255 &&
            first.Component.H == maximumHorizontalSampling &&
            second.Component.H * 2 == maximumHorizontalSampling &&
            third.Component.H * 2 == maximumHorizontalSampling) {
            if (!outputRgba) {
                startX = ComposeYccToRgbHalfChromaPairs(first.Buffer, firstRow,
                    second.Buffer, secondRow, third.Buffer, thirdRow, output, target, width);
            }
#if NET8_0_OR_GREATER
            else if (width >= 8 && Avx2.IsSupported && Ssse3.IsSupported) {
                startX = ComposeYccToRgbaHalfChromaVector(first.Buffer, firstRow,
                    second.Buffer, secondRow, third.Buffer, thirdRow, output, target, width);
            }
#endif
            firstX = startX;
            secondX = thirdX = startX / 2;
            target += startX * outputComponents;
        }

        if (transformYccToRgb && !outputRgba &&
            first.SampleMaximum == 255 && second.SampleMaximum == 255 && third.SampleMaximum == 255 &&
            first.Component.H == maximumHorizontalSampling &&
            second.Component.H == maximumHorizontalSampling &&
            third.Component.H == maximumHorizontalSampling) {
            ComposeYccToRgbFullChroma(first.Buffer.AsSpan(firstRow, width), second.Buffer.AsSpan(secondRow, width),
                third.Buffer.AsSpan(thirdRow, width), output.AsSpan(target, width * 3));
            return;
        }

        for (int x = startX; x < width; x++) {
            byte firstValue = ProjectSampleToByte(first, first.ReadSample(firstRow + firstX));
            byte secondValue = ProjectSampleToByte(second, second.ReadSample(secondRow + secondX));
            byte thirdValue = ProjectSampleToByte(third, third.ReadSample(thirdRow + thirdX));
            if (transformYccToRgb) {
                int red = firstValue + CrToR[thirdValue];
                int green = firstValue + ((CbToG[secondValue] + CrToG[thirdValue]) >> 16);
                int blue = firstValue + CbToB[secondValue];
                output[target++] = ClampToByte(red);
                output[target++] = ClampToByte(green);
                output[target++] = ClampToByte(blue);
            } else {
                output[target++] = firstValue;
                output[target++] = secondValue;
                output[target++] = thirdValue;
            }
            if (outputRgba) output[target++] = byte.MaxValue;

            firstXAccumulator += first.Component.H;
            if (firstXAccumulator >= maximumHorizontalSampling) {
                firstX++;
                firstXAccumulator -= maximumHorizontalSampling;
            }
            secondXAccumulator += second.Component.H;
            if (secondXAccumulator >= maximumHorizontalSampling) {
                secondX++;
                secondXAccumulator -= maximumHorizontalSampling;
            }
            thirdXAccumulator += third.Component.H;
            if (thirdXAccumulator >= maximumHorizontalSampling) {
                thirdX++;
                thirdXAccumulator -= maximumHorizontalSampling;
            }
        }
    }

    private static void ComposeYccToRgbFullChroma(ReadOnlySpan<byte> luma, ReadOnlySpan<byte> cb, ReadOnlySpan<byte> cr, Span<byte> output) {
        cb = cb.Slice(0, luma.Length);
        cr = cr.Slice(0, luma.Length);
        for (int x = 0; x < luma.Length; x++) {
            int value = luma[x], cbSample = cb[x], crSample = cr[x];
            Span<byte> pixel = output.Slice(x * 3, 3);
            pixel[0] = ClampToByte(value + CrToR[crSample]);
            pixel[1] = ClampToByte(value + ((CbToG[cbSample] + CrToG[crSample]) >> 16));
            pixel[2] = ClampToByte(value + CbToB[cbSample]);
        }
    }

    // Packed RGB uses the same chroma sample for both pixels in each complete pair.
    // Return the even width so the general row loop can handle an odd final pixel.
    private static int ComposeYccToRgbHalfChromaPairs(
        byte[] luma, int lumaOffset, byte[] cb, int cbOffset, byte[] cr, int crOffset,
        byte[] output, int target, int width) {
        int pairedWidth = width & ~1;
        for (int x = 0; x < pairedWidth; x += 2) {
            int chromaX = x / 2;
            byte cbSample = cb[cbOffset + chromaX];
            byte crSample = cr[crOffset + chromaX];
            int redOffset = CrToR[crSample];
            int greenOffset = (CbToG[cbSample] + CrToG[crSample]) >> 16;
            int blueOffset = CbToB[cbSample];
            int firstLuma = luma[lumaOffset + x];
            int secondLuma = luma[lumaOffset + x + 1];
            output[target++] = ClampToByte(firstLuma + redOffset);
            output[target++] = ClampToByte(firstLuma + greenOffset);
            output[target++] = ClampToByte(firstLuma + blueOffset);
            output[target++] = ClampToByte(secondLuma + redOffset);
            output[target++] = ClampToByte(secondLuma + greenOffset);
            output[target++] = ClampToByte(secondLuma + blueOffset);
        }
        return pairedWidth;
    }

    private static bool TryComposeGray8(byte[] output, int width, int height,
        BaselineComponentState gray, int maximumHorizontalSampling, int maximumVerticalSampling,
        bool outputRgba, CancellationToken cancellationToken) {
        if (gray.WideBuffer != null || gray.SampleMaximum != 255 ||
            gray.Component.H != maximumHorizontalSampling || gray.Component.V != maximumVerticalSampling) {
            return false;
        }
        byte[] samples = gray.Buffer;
        for (int y = 0; y < height; y++) {
            cancellationToken.ThrowIfCancellationRequested();
            int source = y * gray.Stride;
            if (!outputRgba) {
                Buffer.BlockCopy(samples, source, output, y * width, width);
                continue;
            }
            int target = y * width * 4;
            for (int x = 0; x < width; x++, target += 4) {
                byte value = samples[source + x];
                output[target] = value;
                output[target + 1] = value;
                output[target + 2] = value;
                output[target + 3] = byte.MaxValue;
            }
        }
        return true;
    }

    private static void WriteGrayPixel(byte[] output, int pixel, byte gray, bool outputRgba) {
        int target = pixel * (outputRgba ? 4 : 1);
        output[target] = gray;
        if (!outputRgba) return;
        output[target + 1] = gray;
        output[target + 2] = gray;
        output[target + 3] = 255;
    }

    private static void WriteRgbPixel(byte[] output, int pixel, byte red, byte green, byte blue, bool outputRgba) {
        int target = pixel * (outputRgba ? 4 : 3);
        output[target] = red;
        output[target + 1] = green;
        output[target + 2] = blue;
        if (outputRgba) output[target + 3] = 255;
    }

    private static void WriteCmykPixel(byte[] output, int pixel, byte cyan, byte magenta, byte yellow, byte black, bool outputRgba) {
        int target = pixel * 4;
        if (outputRgba) {
            OfficeColorSpaceConverter.FromCmykBytes(cyan, magenta, yellow, black, out output[target], out output[target + 1], out output[target + 2]);
            output[target + 3] = 255;
            return;
        }
        output[target] = cyan;
        output[target + 1] = magenta;
        output[target + 2] = yellow;
        output[target + 3] = black;
    }

    private static void YccToRgb(int y, int cb, int cr, out byte r, out byte g, out byte b) {
        var rVal = y + CrToR[cr];
        var gVal = y + ((CbToG[cb] + CrToG[cr]) >> 16);
        var bVal = y + CbToB[cb];
        r = ClampToByte(rVal);
        g = ClampToByte(gVal);
        b = ClampToByte(bVal);
    }

    private static int SampleComponent(
        BaselineComponentState[] states,
        int index,
        int x,
        int y,
        int maxH,
        int maxV,
        int fallback,
        bool highQualityChroma,
        bool preserveRaw16 = false,
        int imageWidth = 0, int imageHeight = 0) {
        if (index < 0 || index >= states.Length) return fallback;
        var state = states[index];
        if (!highQualityChroma || (state.Component.H == maxH && state.Component.V == maxV)) {
            var sx = x * state.Component.H / maxH;
            var sy = y * state.Component.V / maxV;
            var stride = state.Stride;
            int sample = state.ReadSample(sy * stride + sx);
            return preserveRaw16 ? sample : ProjectSampleToByte(state, sample);
        }

        int interpolated = (int)Math.Round(SampleComponentBilinear(state, x, y, maxH, maxV, imageWidth, imageHeight));
        return preserveRaw16 ? interpolated : ProjectSampleToByte(state, interpolated);
    }

    private static byte ProjectSampleToByte(BaselineComponentState state, int sample) =>
        state.SampleMaximum == 255 ? (byte)sample :
            (byte)((sample * 255L + state.SampleMaximum / 2) / state.SampleMaximum);

    private static double SampleComponentBilinear(BaselineComponentState state, int x, int y, int maxH, int maxV, int imageWidth, int imageHeight) {
        var stride = state.Stride;
        // Replicate the visible component edge instead of transform-block padding.
        var width = imageWidth > 0 ? (imageWidth * state.Component.H + maxH - 1) / maxH : stride;
        var height = imageHeight > 0 ? (imageHeight * state.Component.V + maxV - 1) / maxV : state.SampleCount / stride;

        var fx = (x + 0.5) * state.Component.H / maxH - 0.5;
        var fy = (y + 0.5) * state.Component.V / maxV - 0.5;

        var x0 = (int)Math.Floor(fx);
        var y0 = (int)Math.Floor(fy);
        var x1 = x0 + 1;
        var y1 = y0 + 1;

        if (x0 < 0) x0 = 0;
        if (y0 < 0) y0 = 0;
        if (x1 >= width) x1 = width - 1;
        if (y1 >= height) y1 = height - 1;

        var dx = fx - x0;
        var dy = fy - y0;

        var p00 = state.ReadSample(y0 * stride + x0);
        var p10 = state.ReadSample(y0 * stride + x1);
        var p01 = state.ReadSample(y1 * stride + x0);
        var p11 = state.ReadSample(y1 * stride + x1);

        var top = p00 + (p10 - p00) * dx;
        var bottom = p01 + (p11 - p01) * dx;
        var value = top + (bottom - top) * dy;
        return value;
    }

    private static void SampleYccToRgb(JpegFrame frame, BaselineComponentState[] states,
        int yIndex, int cbIndex, int crIndex, int x, int y, bool highQualityChroma,
        out byte r, out byte g, out byte b) {
        int midpoint = 1 << (frame.Precision - 1);
        double luma = SampleColorComponent(states, yIndex, x, y, frame.MaxH, frame.MaxV,
            midpoint, highQualityChroma, frame.Width, frame.Height);
        double cb = SampleColorComponent(states, cbIndex, x, y, frame.MaxH, frame.MaxV,
            midpoint, highQualityChroma, frame.Width, frame.Height);
        double cr = SampleColorComponent(states, crIndex, x, y, frame.MaxH, frame.MaxV,
            midpoint, highQualityChroma, frame.Width, frame.Height);
        if (frame.Precision == 8 && luma == (int)luma && cb == (int)cb && cr == (int)cr) {
            YccToRgb((int)luma, (int)cb, (int)cr, out r, out g, out b);
            return;
        }
        // Chroma is centered at 2^(precision-1), not at half the inclusive
        // sample maximum. Convert in native units before projection and clipping;
        // projecting a two-bit neutral chroma value first would turn 2 into 170.
        double scale = 255D / ((1 << frame.Precision) - 1);
        cb -= midpoint;
        cr -= midpoint;
        r = ProjectColorSample((luma + 1.402D * cr) * scale);
        g = ProjectColorSample((luma - .344136286D * cb - .714136286D * cr) * scale);
        b = ProjectColorSample((luma + 1.772D * cb) * scale);
    }

    // Color conversion retains fractional native samples. Raw-component callers
    // continue to receive integer samples through SampleComponent.
    private static double SampleColorComponent(BaselineComponentState[] states, int index,
        int x, int y, int maxH, int maxV, int fallback, bool highQualityChroma, int imageWidth, int imageHeight) {
        if (index < 0 || index >= states.Length) return fallback;
        var state = states[index];
        return highQualityChroma && (state.Component.H != maxH || state.Component.V != maxV)
            ? SampleComponentBilinear(state, x, y, maxH, maxV, imageWidth, imageHeight)
            : SampleComponent(states, index, x, y, maxH, maxV, fallback, false, preserveRaw16: true);
    }

    private static byte ProjectColorSample(double value) =>
        (byte)Math.Max(0, Math.Min(255, Math.Floor(value + .5D)));
}
