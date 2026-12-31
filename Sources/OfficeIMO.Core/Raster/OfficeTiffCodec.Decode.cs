namespace OfficeIMO.Drawing;

internal static partial class OfficeTiffCodec {
    /// <summary>
    /// Attempts to decode grayscale, RGB, RGBA, or device-CMYK TIFF with unsigned 8/12/16-bit or finite floating 16/24/32/64-bit samples, or packed 1/4-bit grayscale and 1/4/8-bit palette TIFF using
    /// chunky or planar strips or tiles with uncompressed, LZW, PackBits, or Deflate payloads.
    /// Bilevel CCITT, baseline eight-bit, extended-sequential eight/twelve-bit and Huffman/arithmetic lossless two-through-sixteen-bit JPEG TIFF
    /// are supported, including bounded legacy compression-6 layouts.
    /// Floating samples are normalized device components. BigTIFF files hold the same image data behind 64-bit offsets.
    /// </summary>
    public static bool TryDecode(byte[]? encodedBytes, out OfficeRasterImage? image) =>
        TryDecodePage(encodedBytes, 0, options: null, out image);

    /// <summary>Attempts to decode one zero-based page from a bounded TIFF or BigTIFF container.</summary>
    public static bool TryDecodePage(byte[]? encodedBytes, int pageIndex, out OfficeRasterImage? image) =>
        TryDecodePage(encodedBytes, pageIndex, options: null, out image);

    internal static bool TryDecodePage(
        byte[]? encodedBytes,
        int pageIndex,
        OfficeRasterDecodeOptions? options,
        out OfficeRasterImage? image,
        OfficeIccColorProfile? colorProfile = null,
        OfficeIccRenderingIntent renderingIntent = OfficeIccRenderingIntent.RelativeColorimetric) {
        image = null;
        ArgumentOutOfRangeException.ThrowIfNegative(pageIndex);
        OfficeRasterDecodeOptions effective = options ?? new OfficeRasterDecodeOptions();
        effective.Validate();
        effective.CancellationToken.ThrowIfCancellationRequested();
        if (!IsTiffOrBigTiff(encodedBytes) || encodedBytes == null ||
            encodedBytes.Length > effective.MaxEncodedBytes ||
            !OfficeTiffStructureValidator.TryValidate(
                encodedBytes, 0, encodedBytes.Length, effective.CancellationToken, allowBigTiff: true)) {
            return false;
        }
        try {
            var layout = new TiffLayout(encodedBytes);
            bool littleEndian = layout.LittleEndian;
            int ifdOffset = layout.FirstDirectory;
            var visitedIfds = new System.Collections.Generic.HashSet<int>();
            int currentPageIndex = 0;
            while (ifdOffset != 0) {
                effective.CancellationToken.ThrowIfCancellationRequested();
                if (visitedIfds.Count >= MaximumIfdCount || !visitedIfds.Add(ifdOffset) ||
                    !layout.TryReadDirectory(ifdOffset, effective.CancellationToken, out Dictionary<int, TiffEntry> entries, out int nextIfdOffset)) {
                    return false;
                }
                if (currentPageIndex != pageIndex) {
                    ifdOffset = nextIfdOffset;
                    currentPageIndex++;
                    continue;
                }

                if (!TryReadScalar(encodedBytes, entries, 256, littleEndian, out int width) ||
                    !TryReadScalar(encodedBytes, entries, 257, littleEndian, out int height) ||
                    !IsWithinPixelLimit(width, height, effective.MaxDecodedPixels)) {
                    return false;
                }

                if (!TryReadScalarOrDefault(encodedBytes, entries, 259, littleEndian, 1, out int compression) ||
                    !TryReadScalarOrDefault(encodedBytes, entries, 262, littleEndian, 2, out int photometric) ||
                    !TryReadRowsPerStrip(encodedBytes, entries, littleEndian, height, out int rowsPerStrip) ||
                    !TryReadScalarOrDefault(encodedBytes, entries, 284, littleEndian, 1, out int planarConfiguration) ||
                    !TryReadScalarOrDefault(encodedBytes, entries, 317, littleEndian, 1, out int predictor)) {
                    return false;
                }
                int orientation = 1;
                if (effective.ApplyExifOrientation && !effective.IgnoreTiffOrientation &&
                    !TryReadScalarOrDefault(encodedBytes, entries, 274, littleEndian, 1, out orientation)) return false;
                if (!TryGetBaseSampleCount(photometric, out int baseSamples) ||
                    !TryReadScalarOrDefault(encodedBytes, entries, 277, littleEndian, baseSamples, out int samples)) {
                    return false;
                }
                if (photometric == 5 &&
                    (!TryReadScalarOrDefault(encodedBytes, entries, 332, littleEndian, 1, out int inkSet) ||
                     inkSet != 1)) {
                    return false;
                }
                if ((compression != (int)OfficeTiffCompression.None &&
                     compression != (int)OfficeTiffCompression.Lzw &&
                     compression != (int)OfficeTiffCompression.PackBits &&
                     compression != (int)OfficeTiffCompression.Deflate &&
                     compression != 32946 && compression != 6 && compression != 7 && !IsTiffFaxCompression(compression)) ||
                    orientation < 1 || orientation > 8 ||
                    !TryGetAlphaSample(encodedBytes, entries, littleEndian, samples, baseSamples, out int alphaIndex, out int alphaKind) ||
                    rowsPerStrip < 1 ||
                    (planarConfiguration != 1 && planarConfiguration != 2) ||
                    (predictor < 1 || predictor > 3)) {
                    return false;
                }

                if (!TryGetSampleByteCount(encodedBytes, entries, littleEndian, samples, photometric, compression, out int sampleBytes, out bool floating, out int packedBits, out int sampleBits) ||
                    (IsTiffFaxCompression(compression) && (packedBits != 1 || photometric > 1)) ||
                    (photometric == 6 && compression != 6 && compression != 7) ||
                    ((compression == 6 || compression == 7) && ((sampleBytes != 1 && sampleBytes != 2) || floating || packedBits != 0 || predictor != 1 ||
                        photometric == 3)) ||
                    (packedBits != 0 || sampleBits == 12 ? predictor != 1 : !IsSupportedSamplePredictor(predictor, floating, compression))) {
                    return false;
                }

                OfficeDeepSamples? deepSamples = effective.DeepSamples;
                if (deepSamples != null) deepSamples.SourceBits = sampleBits;

                int[]? colorMap = null;
                if (photometric == 3 &&
                    !TryReadValues(encodedBytes, entries, 320, littleEndian, 3 * (1 << (packedBits == 0 ? 8 : packedBits)), out colorMap)) {
                    return false;
                }

                if (colorProfile != null &&
                    !((photometric == 0 || photometric == 1) && colorProfile.ComponentCount == 1 ||
                      (photometric == 2 || photometric == 3 || photometric == 6) && colorProfile.ComponentCount == 3 ||
                      photometric == 5 && colorProfile.ComponentCount == 4)) return false;
                double[]? colorComponents = colorProfile == null ? null : new double[colorProfile.ComponentCount];
                long maximumDecodeWorkBytes = OfficeRasterGuards.MaxDecodedBytes - effective.RetainedManagedBytes;
                if (maximumDecodeWorkBytes < 1L) return false;
                // Straight-alpha RGBA8 samples are already the raster layout, so they are not copied.
                bool rasterLayout = orientation == 1 && !floating && sampleBytes == 1 && sampleBits == 8 &&
                    packedBits == 0 && colorProfile == null && photometric == 2 && samples == 4 &&
                    alphaIndex == 3 && alphaKind == 2;
                var decodeWorkBudget = new TiffValidationBudget(maximumDecodeWorkBytes);
                decodeWorkBudget.AddRaster((long)width * height);
                if (!TryDecodePixelSegments(encodedBytes, entries, littleEndian, width, height, samples, sampleBytes, sampleBits, packedBits, photometric,
                        compression, planarConfiguration, predictor, floating, baseSamples, alphaIndex, effective, decodeWorkBudget,
                        retainPixels: true, out byte[] source, out TiffJpegColorTransform? jpegColor, rasterLayout)) return false;

                if (rasterLayout && jpegColor == null && source.Length == checked(width * height * 4)) {
                    image = OfficeRasterImage.FromOwnedRgba32(width, height, source);
                    return true;
                }
                int orientedWidth = orientation >= 5 ? height : width;
                int orientedHeight = orientation >= 5 ? width : height;
                byte[] rgba = OfficeRasterGuards.AllocateRgba32Uninitialized(orientedWidth, orientedHeight, "TIFF decoded pixels exceed the managed limit.");
                if (orientation == 1 && jpegColor == null && !floating && sampleBytes == 1 && sampleBits == 8 &&
                    packedBits == 0 && colorProfile == null && photometric == 2 && samples == 3) {
                    for (int y = 0; y < height; y++) {
                        OfficePngReader.ExpandRgb8Row(source, y * width * 3, rgba, y * width * 4, width, effective.CancellationToken);
                    }
                    image = OfficeRasterImage.FromOwnedRgba32(width, height, rgba);
                    return true;
                }
                // Colors from an ICC profile have eight bits.
                ushort[]? deep = sampleBytes < 2 || colorProfile != null ? null : OfficeDeepSamples.Allocate(
                    deepSamples, orientedWidth, orientedHeight, effective.RetainedManagedBytes + encodedBytes.LongLength + rgba.LongLength, source.LongLength);
                int scale = deep == null ? byte.MaxValue : ushort.MaxValue;
                for (int y = 0; y < height; y++) {
                    if ((y & 31) == 0) effective.CancellationToken.ThrowIfCancellationRequested();
                    for (int x = 0; x < width; x++) {
                        if ((x & 0xFFF) == 0) effective.CancellationToken.ThrowIfCancellationRequested();
                        int sourcePixel = ((y * width) + x) * samples * sampleBytes;
                        ResolveOrientedPixel(x, y, width, height, orientation, out int targetX, out int targetY);
                        int targetPixel = ((targetY * orientedWidth) + targetX) * 4;
                        int red, green, blue, alpha;
                        if (jpegColor != null) {
                            jpegColor.ConvertPixel(source, sourcePixel, sampleBytes, samples, littleEndian,
                                alphaIndex, alphaKind, colorComponents, scale, out red, out green, out blue, out alpha);
                        } else if (floating) {
                            ConvertFloatingPixel(source, sourcePixel, sampleBytes, littleEndian, photometric,
                                alphaIndex, alphaKind, colorComponents, scale,
                                out red, out green, out blue, out alpha);
                        } else if (sampleBytes == 2) {
                            ConvertUnsigned16Pixel(source, sourcePixel, littleEndian, photometric, (1 << sampleBits) - 1,
                                alphaIndex, alphaKind, colorComponents, scale,
                                out red, out green, out blue, out alpha);
                        } else {
                            alpha = alphaIndex >= 0
                                ? source[sourcePixel + alphaIndex]
                                : 255;
                            ConvertPixel(source, sourcePixel, photometric == 6 ? 2 : photometric, alphaKind, (byte)alpha, colorMap,
                                out byte r, out byte g, out byte b);
                            red = r; green = g; blue = b;
                            if (colorProfile != null) {
                                if (photometric == 5) {
                                    for (int channel = 0; channel < 4; channel++) {
                                        byte sample = source[sourcePixel + channel];
                                        colorComponents![channel] = (alphaKind == 1 ? Unpremultiply(sample, (byte)alpha) : sample) / 255D;
                                    }
                                } else {
                                    colorComponents![0] = red / 255D;
                                    if (colorComponents.Length == 3) { colorComponents[1] = green / 255D; colorComponents[2] = blue / 255D; }
                                }
                            }
                        }
                        if (colorProfile != null) {
                            if (!colorProfile.TryConvert(colorComponents!, renderingIntent, out OfficeColor converted)) return false;
                            red = converted.R; green = converted.G; blue = converted.B;
                        }
                        if (deep != null) {
                            deep[targetPixel] = (ushort)red;
                            deep[targetPixel + 1] = (ushort)green;
                            deep[targetPixel + 2] = (ushort)blue;
                            deep[targetPixel + 3] = (ushort)alpha;
                            red = OfficeDeepSamples.ToByte(red); green = OfficeDeepSamples.ToByte(green);
                            blue = OfficeDeepSamples.ToByte(blue); alpha = OfficeDeepSamples.ToByte(alpha);
                        }
                        rgba[targetPixel] = (byte)red;
                        rgba[targetPixel + 1] = (byte)green;
                        rgba[targetPixel + 2] = (byte)blue;
                        rgba[targetPixel + 3] = (byte)alpha;
                    }
                }
                if (deepSamples != null) deepSamples.Rgba = deep;
                image = OfficeRasterImage.FromOwnedRgba32(orientedWidth, orientedHeight, rgba);
                return true;
            }
            return false;
        } catch (ArgumentException) {
            return false;
        } catch (FormatException) {
            return false;
        } catch (OverflowException) {
            return false;
        }
    }

}
