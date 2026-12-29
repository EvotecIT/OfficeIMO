using System.Text;
using System.Globalization;
using OfficeIMO.Drawing;
using OfficeIMO.Pdf.Filters;
using OfficeIMO.Internal;

namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    private static readonly AsyncLocal<Action<PngRowLoopKind, int>?> PngRowLoopObserver = new AsyncLocal<Action<PngRowLoopKind, int>?>();
    private const long MaxPngPixelCount = 100_000_000L;
    private const long MaxPngExpandedBytes = 256L * 1024L * 1024L;
    private const int MaxPngDecodedBytes = 256 * 1024 * 1024;
    private const long MaxPngStoredRowBytes = 2L * 1024 * 1024 * 1024;

    internal sealed class PdfImageStream {
        public byte[] Data { get; set; } = Array.Empty<byte>();
        public string DictionarySuffix { get; set; } = string.Empty;
        public int PixelWidth { get; set; }
        public int PixelHeight { get; set; }
        public int BitsPerComponent { get; set; } = 8;
        public OfficeImageOrientation Orientation { get; set; } = OfficeImageOrientation.Normal;
        internal int LayoutPixelWidth => Orientation >= OfficeImageOrientation.Transpose ? PixelHeight : PixelWidth;
        internal int LayoutPixelHeight => Orientation >= OfficeImageOrientation.Transpose ? PixelWidth : PixelHeight;
        public PdfImageStream? SoftMask { get; set; }
        /// <summary>What to report when the colors of the source are only approximated, or <c>null</c>.</summary>
        internal string? ColorNote { get; set; }
        /// <summary>The records of a Windows metafile that the samples do not show, or <c>null</c>.</summary>
        internal string? OmittedContent { get; set; }
        /// <summary>Bits per channel of a converted source when they are more than eight, otherwise zero.</summary>
        internal int DeepSourceBits { get; set; }
        /// <summary>True for a one-bit <c>/Mask</c> that leaves set samples unpainted, instead of a <c>/SMask</c>.</summary>
        internal bool IsStencilMask { get; set; }
        public byte[]? IccProfile { get; set; }
        public int IccComponents { get; set; }
        public byte[]? IndexedPalette { get; set; }

        /// <summary>
        /// Creates a writable descriptor over the immutable prepared stream payloads.
        /// PDF/X conversion may replace descriptor properties, so each write receives
        /// its own object graph while reusing the already compressed byte arrays.
        /// </summary>
        internal PdfImageStream CloneForWrite() => new() {
            Data = Data,
            DictionarySuffix = DictionarySuffix,
            PixelWidth = PixelWidth,
            PixelHeight = PixelHeight,
            BitsPerComponent = BitsPerComponent,
            Orientation = Orientation,
            ColorNote = ColorNote,
            OmittedContent = OmittedContent,
            DeepSourceBits = DeepSourceBits,
            IsStencilMask = IsStencilMask,
            IccProfile = IccProfile,
            IccComponents = IccComponents,
            IndexedPalette = IndexedPalette,
            SoftMask = SoftMask?.CloneForWrite()
        };
    }

    internal static bool TryGetPngImageData(byte[] data, out PdfImageStream image, out string? unsupportedReason) {
        return TryGetPngImageData(data, CancellationToken.None, out image, out unsupportedReason);
    }

    internal static bool TryGetPngImageData(
        byte[] data,
        CancellationToken cancellationToken,
        out PdfImageStream image,
        out string? unsupportedReason) {
        if (!TryGetPngImageDataCore(data, cancellationToken, out image, out unsupportedReason)) return false;
        AttachImageIccProfile(data, OfficeImageFormat.Png, image, image.DictionarySuffix.Contains("/DeviceGray") ? 1 : 3, cancellationToken);
        return true;
    }

    private static bool TryGetPngImageDataCore(byte[] data, CancellationToken cancellationToken,
        out PdfImageStream image, out string? unsupportedReason) {
        image = new PdfImageStream();
        unsupportedReason = null;
        cancellationToken.ThrowIfCancellationRequested();

        if (data.Length < 33 || !IsPng(data)) {
            unsupportedReason = "Bytes are not a PNG image.";
            return false;
        }

        int offset = 8;
        int width = 0;
        int height = 0;
        int bitDepth = 0;
        int colorType = -1;
        int compression = 0;
        int filter = 0;
        int interlace = 0;
        byte[]? palette = null;
        byte[]? transparency = null;
        bool hasIccChunk = false;
        var idat = new MemoryStream();

        while (offset + 12 <= data.Length) {
            cancellationToken.ThrowIfCancellationRequested();
            int length = ReadInt32BigEndian(data, offset);
            long chunkEnd = (long)offset + 12L + length;
            if (length < 0 || chunkEnd > data.Length) {
                unsupportedReason = "PNG chunk length is invalid.";
                return false;
            }

            string type = Encoding.ASCII.GetString(data, offset + 4, 4);
            int chunkData = offset + 8;
            if (!IsPngChunkCrcValid(data, offset, length, cancellationToken)) {
                unsupportedReason = "PNG chunk CRC is invalid.";
                return false;
            }

            if (type == "IHDR") {
                if (length < 13) {
                    unsupportedReason = "PNG IHDR chunk is invalid.";
                    return false;
                }

                width = ReadInt32BigEndian(data, chunkData);
                height = ReadInt32BigEndian(data, chunkData + 4);
                bitDepth = data[chunkData + 8];
                colorType = data[chunkData + 9];
                compression = data[chunkData + 10];
                filter = data[chunkData + 11];
                interlace = data[chunkData + 12];
            } else if (type == "iCCP") {
                if (hasIccChunk || palette != null || idat.Length > 0) {
                    unsupportedReason = "PNG ICC profiles must occur once before palette and image data.";
                    return false;
                }
                hasIccChunk = true;
            } else if (type == "IDAT") {
                idat.Write(data, chunkData, length);
            } else if (type == "PLTE") {
                if (length == 0 || length % 3 != 0 || length > 768) {
                    unsupportedReason = "PNG palette chunk is invalid.";
                    return false;
                }

                palette = new byte[length];
                CopyBytesWithCancellation(data, chunkData, palette, 0, length, cancellationToken);
            } else if (type == "tRNS") {
                transparency = new byte[length];
                CopyBytesWithCancellation(data, chunkData, transparency, 0, length, cancellationToken);
            } else if (type == "IEND") {
                break;
            }

            offset = (int)chunkEnd;
        }

        if (width <= 0 || height <= 0) {
            unsupportedReason = "PNG dimensions are missing.";
            return false;
        }

        if (idat.Length == 0) {
            unsupportedReason = "PNG image data is missing.";
            return false;
        }

        if (colorType == 0) {
            if (bitDepth != 1 && bitDepth != 2 && bitDepth != 4 && bitDepth != 8 && bitDepth != 16) {
                unsupportedReason = "Grayscale PNG images must use 1, 2, 4, 8, or 16 bits per pixel.";
                return false;
            }
        } else if (colorType == 3) {
            if (bitDepth != 1 && bitDepth != 2 && bitDepth != 4 && bitDepth != 8) {
                unsupportedReason = "Indexed-color PNG images must use 1, 2, 4, or 8 bits per pixel.";
                return false;
            }
        } else if (bitDepth != 8 && bitDepth != 16) {
            unsupportedReason = "Only 8-bit and 16-bit PNG images are currently supported for grayscale-alpha, RGB, and RGBA PNG images.";
            return false;
        }

        if (compression != 0 || filter != 0) {
            unsupportedReason = "Unsupported PNG compression or filter method.";
            return false;
        }

        if (interlace != 0 && interlace != 1) {
            unsupportedReason = "Unsupported PNG interlace method.";
            return false;
        }

        if (transparency != null && (colorType == 4 || colorType == 6)) {
            unsupportedReason = "PNG transparency chunks are not valid for grayscale-alpha or RGBA PNG images.";
            return false;
        }

        // Opaque gray and RGB rows go into the PDF as they are stored and are only read through, so they may be much larger.
        bool keepsStoredRows = interlace == 0 && transparency == null && (colorType == 0 || colorType == 2) && bitDepth <= 8;
        if (!keepsStoredRows && !TryValidatePngResourceLimits(width, height, bitDepth, colorType, out unsupportedReason)) {
            return false;
        }

        byte[] streamData = ToArrayWithCancellation(idat, cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        if (interlace == 1 &&
            !TryNormalizeAdam7PngData(streamData, width, height, bitDepth, colorType, cancellationToken, out streamData, out unsupportedReason)) {
            return false;
        }
        cancellationToken.ThrowIfCancellationRequested();

        int colors;
        string colorSpace;
        if (colorType == 0) {
            if (bitDepth == 16) {
                return TryExpand16BitPng(streamData, width, height, colorType, transparency, cancellationToken, out image, out unsupportedReason);
            }

            if (bitDepth != 8 && transparency != null) {
                return TryExpandPackedGrayscalePng(streamData, width, height, bitDepth, transparency, cancellationToken, out image, out unsupportedReason);
            }

            if (transparency != null) {
                return TrySplitPngTransparency(streamData, width, height, colorType, transparency, cancellationToken, out image, out unsupportedReason);
            }

            colors = 1;
            colorSpace = "/DeviceGray";
        } else if (colorType == 2) {
            if (bitDepth == 16) {
                return TryExpand16BitPng(streamData, width, height, colorType, transparency, cancellationToken, out image, out unsupportedReason);
            }

            if (transparency != null) {
                return TrySplitPngTransparency(streamData, width, height, colorType, transparency, cancellationToken, out image, out unsupportedReason);
            }

            colors = 3;
            colorSpace = "/DeviceRGB";
        } else if (colorType == 3) {
            if (!TryExpandIndexedPng(streamData, width, height, bitDepth, palette, transparency, cancellationToken, out image, out unsupportedReason)) {
                return false;
            }

            return true;
        } else if (colorType == 4 || colorType == 6) {
            if (bitDepth == 16) {
                return TryExpand16BitPng(streamData, width, height, colorType, transparency, cancellationToken, out image, out unsupportedReason);
            }

            if (!TrySplitPngAlpha(streamData, width, height, colorType, cancellationToken, out image, out unsupportedReason)) {
                return false;
            }

            return true;
        } else {
            unsupportedReason = "Only grayscale, grayscale-alpha, indexed-color, RGB, and RGBA PNG images are currently supported.";
            return false;
        }

        if (!TryValidatePngPassThroughData(streamData, width, height, colors, bitDepth, cancellationToken, out unsupportedReason)) {
            return false;
        }
        cancellationToken.ThrowIfCancellationRequested();

        image = new PdfImageStream {
            Data = streamData,
            PixelWidth = width,
            PixelHeight = height,
            BitsPerComponent = bitDepth,
            DictionarySuffix = BuildPngPredictorDictionarySuffix(colorSpace, colors, width, bitDepth)
        };
        return true;
    }

    internal static bool TryGetJpegComponentCount(byte[] data, out int componentCount) {
        return TryGetJpegComponentCount(data, CancellationToken.None, out componentCount);
    }

    internal static bool TryGetJpegComponentCount(
        byte[] data,
        CancellationToken cancellationToken,
        out int componentCount) {
        return TryGetJpegFrameMetadata(data, cancellationToken, out componentCount, out _);
    }

    internal static bool TryGetJpegFrameMetadata(byte[] data, out int componentCount, out int samplePrecision) {
        return TryGetJpegFrameMetadata(data, CancellationToken.None, out componentCount, out samplePrecision);
    }

    private static bool TryGetJpegFrameMetadata(
        byte[] data,
        CancellationToken cancellationToken,
        out int componentCount,
        out int samplePrecision) =>
        TryGetJpegFrameMetadata(data, cancellationToken, out componentCount, out samplePrecision, out _);

    internal static bool TryGetJpegFrameMetadata(
        byte[] data, CancellationToken cancellationToken, out int componentCount,
        out int samplePrecision, out byte frameMarker) {
        frameMarker = 0;
        componentCount = 0;
        samplePrecision = 0;
        cancellationToken.ThrowIfCancellationRequested();
        if (data == null || data.Length < 4 || data[0] != 0xFF || data[1] != 0xD8) return false;
        int offset = 2;
        while (offset < data.Length) {
            if ((offset & 0xFFFF) == 0) cancellationToken.ThrowIfCancellationRequested();
            if (data[offset] != 0xFF) return false;
            while (offset < data.Length && data[offset] == 0xFF) offset++;
            if (offset >= data.Length) return false;
            byte marker = data[offset++];
            if (marker == 0xD9 || marker == 0xDA) return false;
            if (marker == 0x01 || (marker >= 0xD0 && marker <= 0xD7)) continue;
            if (marker == 0x00 || marker == 0xD8 || offset + 2 > data.Length) return false;
            int segmentLength = (data[offset] << 8) | data[offset + 1];
            if (segmentLength < 2 || (long)offset + segmentLength > data.Length) return false;
            if (marker is 0xC0 or 0xC1 or 0xC2 or 0xC3 or 0xC5 or 0xC6 or 0xC7 or 0xC9 or 0xCA or 0xCB or 0xCD or 0xCE or 0xCF) {
                if (segmentLength < 8) return false;
                frameMarker = marker;
                samplePrecision = data[offset + 2];
                componentCount = data[offset + 7];
                return samplePrecision > 0 && componentCount > 0;
            }
            offset += segmentLength;
        }
        return false;
    }

    private static bool TrySplitPngTransparency(byte[] compressedData, int width, int height, int colorType, byte[] transparency, CancellationToken cancellationToken, out PdfImageStream image, out string? unsupportedReason) {
        image = new PdfImageStream();
        unsupportedReason = null;

        int sourceChannels = colorType == 0 ? 1 : 3;
        int requiredTransparencyLength = colorType == 0 ? 2 : 6;
        if (transparency.Length < requiredTransparencyLength) {
            unsupportedReason = colorType == 0
                ? "Grayscale PNG transparency chunk is invalid."
                : "RGB PNG transparency chunk is invalid.";
            return false;
        }

        if (!TryDecodePngData(compressedData, cancellationToken, out byte[] decoded, out unsupportedReason)) {
            return false;
        }

        if (!TryGetPngCheckedLength(width, height, sourceChannels, includeFilterByte: true, out int expectedLength)) {
            unsupportedReason = "PNG dimensions exceed supported limits.";
            return false;
        }

        if (decoded.Length < expectedLength) {
            unsupportedReason = "PNG image data ended before all transparency scanlines were decoded.";
            return false;
        }

        if (!TryUnfilterPngRows(decoded, width, height, sourceChannels, cancellationToken, out var rawPixels, out unsupportedReason)) {
            return false;
        }

        if (!TryGetPngCheckedLength(width, height, sourceChannels, includeFilterByte: true, out int baseRowsLength) ||
            !TryGetPngCheckedLength(width, height, 1, includeFilterByte: true, out int alphaRowsLength)) {
            unsupportedReason = "PNG dimensions exceed supported limits.";
            return false;
        }

        byte[] baseRows = new byte[baseRowsLength];
        byte[] alphaRows = new byte[alphaRowsLength];
        int transparentGray = ReadUInt16BigEndian(transparency, 0);
        int transparentRed = colorType == 2 ? ReadUInt16BigEndian(transparency, 0) : -1;
        int transparentGreen = colorType == 2 ? ReadUInt16BigEndian(transparency, 2) : -1;
        int transparentBlue = colorType == 2 ? ReadUInt16BigEndian(transparency, 4) : -1;

        for (int row = 0; row < height; row++) {
            cancellationToken.ThrowIfCancellationRequested();
            int baseRowStart = row * (1 + width * sourceChannels);
            int alphaRowStart = row * (1 + width);
            baseRows[baseRowStart] = 0;
            alphaRows[alphaRowStart] = 0;

            int sourceRowStart = row * width * sourceChannels;
            for (int pixel = 0; pixel < width; pixel++) {
                CheckPngLoopCancellation(PngRowLoopKind.TransparencySplit, pixel, cancellationToken);
                int sourcePixel = sourceRowStart + pixel * sourceChannels;
                int basePixel = baseRowStart + 1 + pixel * sourceChannels;
                CopyBytesWithCancellation(rawPixels, sourcePixel, baseRows, basePixel, sourceChannels, cancellationToken);

                bool isTransparent = colorType == 0
                    ? rawPixels[sourcePixel] == transparentGray
                    : rawPixels[sourcePixel] == transparentRed &&
                      rawPixels[sourcePixel + 1] == transparentGreen &&
                      rawPixels[sourcePixel + 2] == transparentBlue;
                alphaRows[alphaRowStart + 1 + pixel] = isTransparent ? (byte)0 : (byte)255;
            }
        }

        string colorSpace = colorType == 0 ? "/DeviceGray" : "/DeviceRGB";
        image = new PdfImageStream {
            Data = DeflateZlib(FilterPngScanlines(baseRows, width * sourceChannels, height, sourceChannels, cancellationToken), cancellationToken),
            PixelWidth = width,
            PixelHeight = height,
            DictionarySuffix = BuildPngPredictorDictionarySuffix(colorSpace, sourceChannels, width),
            SoftMask = new PdfImageStream {
                Data = DeflateZlib(FilterPngScanlines(alphaRows, width, height, 1, cancellationToken), cancellationToken),
                PixelWidth = width,
                PixelHeight = height,
                DictionarySuffix = BuildPngPredictorDictionarySuffix("/DeviceGray", 1, width)
            }
        };
        return true;
    }

    private static bool HasPaletteTransparency(byte[]? paletteAlpha) =>
        paletteAlpha != null && paletteAlpha.Any(alpha => alpha < 255);

    private static int ReadPackedPngSample(byte[] packedRows, int rowStart, int pixelIndex, int bitDepth) {
        if (bitDepth == 8) {
            return packedRows[rowStart + pixelIndex];
        }

        int samplesPerByte = 8 / bitDepth;
        int sourceByte = packedRows[rowStart + pixelIndex / samplesPerByte];
        int shift = (samplesPerByte - 1 - (pixelIndex % samplesPerByte)) * bitDepth;
        int mask = (1 << bitDepth) - 1;
        return (sourceByte >> shift) & mask;
    }

    private static byte ScalePackedSampleToByte(int sample, int maxSample) =>
        (byte)Math.Round(sample * 255.0 / maxSample, MidpointRounding.AwayFromZero);

    private static int ReadUInt16BigEndian(byte[] data, int offset) =>
        offset + 2 <= data.Length
            ? (data[offset] << 8) | data[offset + 1]
            : 0;

    private static bool TrySplitPngAlpha(byte[] compressedData, int width, int height, int colorType, CancellationToken cancellationToken, out PdfImageStream image, out string? unsupportedReason) {
        image = new PdfImageStream();
        unsupportedReason = null;

        int sourceChannels = colorType == 4 ? 2 : 4;
        int baseChannels = colorType == 4 ? 1 : 3;
        if (!TryDecodePngData(compressedData, cancellationToken, out byte[] decoded, out unsupportedReason)) {
            return false;
        }

        if (!TryGetPngCheckedLength(width, height, sourceChannels, includeFilterByte: true, out int expectedLength)) {
            unsupportedReason = "PNG dimensions exceed supported limits.";
            return false;
        }

        if (decoded.Length < expectedLength) {
            unsupportedReason = "PNG image data ended before all alpha scanlines were decoded.";
            return false;
        }

        if (!TryUnfilterPngRows(decoded, width, height, sourceChannels, cancellationToken, out var rawPixels, out unsupportedReason)) {
            return false;
        }

        if (!TryGetPngCheckedLength(width, height, baseChannels, includeFilterByte: true, out int alphaBaseRowsLength) ||
            !TryGetPngCheckedLength(width, height, 1, includeFilterByte: true, out int splitAlphaRowsLength)) {
            unsupportedReason = "PNG dimensions exceed supported limits.";
            return false;
        }

        byte[] baseRows = new byte[alphaBaseRowsLength];
        byte[] alphaRows = new byte[splitAlphaRowsLength];
        bool opaque = true;
        for (int row = 0; row < height; row++) {
            cancellationToken.ThrowIfCancellationRequested();
            int baseRowStart = row * (1 + width * baseChannels);
            int alphaRowStart = row * (1 + width);
            baseRows[baseRowStart] = 0;
            alphaRows[alphaRowStart] = 0;

            int sourceRowStart = row * width * sourceChannels;
            for (int pixel = 0; pixel < width; pixel++) {
                CheckPngLoopCancellation(PngRowLoopKind.AlphaSplit, pixel, cancellationToken);
                int sourcePixel = sourceRowStart + pixel * sourceChannels;
                int basePixel = baseRowStart + 1 + pixel * baseChannels;
                int alphaPixel = alphaRowStart + 1 + pixel;

                for (int channel = 0; channel < baseChannels; channel++) {
                    baseRows[basePixel + channel] = rawPixels[sourcePixel + channel];
                }

                byte alpha = rawPixels[sourcePixel + sourceChannels - 1];
                alphaRows[alphaPixel] = alpha;
                opaque &= alpha == 255;
            }
        }

        string colorSpace = colorType == 4 ? "/DeviceGray" : "/DeviceRGB";
        image = new PdfImageStream {
            Data = DeflateZlib(FilterPngScanlines(baseRows, width * baseChannels, height, baseChannels, cancellationToken), cancellationToken),
            PixelWidth = width,
            PixelHeight = height,
            DictionarySuffix = BuildPngPredictorDictionarySuffix(colorSpace, baseChannels, width),
            // Many programs store an alpha channel for pictures that show nothing of the page.
            SoftMask = opaque ? null : new PdfImageStream {
                Data = DeflateZlib(FilterPngScanlines(alphaRows, width, height, 1, cancellationToken), cancellationToken),
                PixelWidth = width,
                PixelHeight = height,
                DictionarySuffix = BuildPngPredictorDictionarySuffix("/DeviceGray", 1, width)
            }
        };
        return true;
    }

    private static bool TryUnfilterPngRows(byte[] decoded, int width, int height, int bytesPerPixel, CancellationToken cancellationToken, out byte[] rawPixels, out string? unsupportedReason) {
        rawPixels = Array.Empty<byte>();
        unsupportedReason = null;

        if (!TryGetPngCheckedLength(width, height, bytesPerPixel, includeFilterByte: false, out int rawLength) ||
            !TryGetPngCheckedLength(width, height, bytesPerPixel, includeFilterByte: true, out int expectedLength)) {
            unsupportedReason = "PNG dimensions exceed supported limits.";
            return false;
        }

        int stride = rawLength / height;
        int sourceRowLength = expectedLength / height;
        if (decoded.Length < expectedLength) {
            unsupportedReason = "PNG scanline data is incomplete.";
            return false;
        }

        rawPixels = new byte[rawLength];
        byte[] previous = new byte[stride];
        byte[] current = new byte[stride];

        for (int row = 0; row < height; row++) {
            cancellationToken.ThrowIfCancellationRequested();
            int sourceRow = row * sourceRowLength;
            int filterType = decoded[sourceRow];
            CopyBytesWithCancellation(decoded, sourceRow + 1, current, 0, stride, cancellationToken);

            for (int i = 0; i < stride; i++) {
                CheckPngLoopCancellation(PngRowLoopKind.Unfilter, i, cancellationToken);
                int left = i >= bytesPerPixel ? current[i - bytesPerPixel] : 0;
                int up = previous[i];
                int upLeft = i >= bytesPerPixel ? previous[i - bytesPerPixel] : 0;

                switch (filterType) {
                    case 0:
                        break;
                    case 1:
                        current[i] = unchecked((byte)(current[i] + left));
                        break;
                    case 2:
                        current[i] = unchecked((byte)(current[i] + up));
                        break;
                    case 3:
                        current[i] = unchecked((byte)(current[i] + ((left + up) >> 1)));
                        break;
                    case 4:
                        current[i] = unchecked((byte)(current[i] + PaethPredictor(left, up, upLeft)));
                        break;
                    default:
                        unsupportedReason = "Unsupported PNG scanline filter: " + filterType.ToString(CultureInfo.InvariantCulture) + ".";
                        return false;
                }
            }

            CopyBytesWithCancellation(current, 0, rawPixels, row * stride, stride, cancellationToken);
            CopyBytesWithCancellation(current, 0, previous, 0, stride, cancellationToken);
        }

        return true;
    }

    private static bool TryDecodePngData(byte[] compressedData, CancellationToken cancellationToken, out byte[] decoded, out string? unsupportedReason) {
        if (!FlateDecoder.TryDecode(compressedData, MaxPngDecodedBytes, out decoded, out _, cancellationToken)) {
            unsupportedReason = "PNG image data exceeds the supported decompressed size limit.";
            return false;
        }

        unsupportedReason = null;
        return true;
    }

    private static bool TryValidatePngResourceLimits(int width, int height, int bitDepth, int colorType, out string? unsupportedReason) {
        unsupportedReason = null;
        long pixels = (long)width * height;
        if (pixels > MaxPngPixelCount) {
            unsupportedReason = "PNG dimensions exceed the supported pixel count limit.";
            return false;
        }

        if (!TryGetPngChannelCount(colorType, out int channels) ||
            !TryGetPngRowByteCount(width, channels * bitDepth, out int rowBytes) ||
            !TryGetPngScanlineLength(rowBytes, height, out int _)) {
            unsupportedReason = "PNG dimensions exceed supported limits.";
            return false;
        }

        int expandedChannels = colorType == 3 || colorType == 6 ? 4 : Math.Max(channels, 1);
        if (colorType == 4) {
            expandedChannels = 2;
        }

        if (!TryGetPngCheckedLength(width, height, expandedChannels, includeFilterByte: true, out int _)) {
            unsupportedReason = "PNG dimensions exceed supported limits.";
            return false;
        }

        return true;
    }

    private static bool TryGetPngCheckedLength(int width, int height, int channels, bool includeFilterByte, out int length) {
        length = 0;
        long rowLength = ((long)width * channels) + (includeFilterByte ? 1 : 0);
        long totalLength = rowLength * height;
        if (rowLength > int.MaxValue || totalLength > int.MaxValue || totalLength > MaxPngExpandedBytes) {
            return false;
        }

        length = (int)totalLength;
        return true;
    }

    private static bool TryGetPngScanlineLength(int rowBytes, int height, out int length) {
        length = 0;
        long totalLength = ((long)rowBytes + 1L) * height;
        if (totalLength > int.MaxValue || totalLength > MaxPngExpandedBytes) {
            return false;
        }

        length = (int)totalLength;
        return true;
    }

    private static int PaethPredictor(int left, int up, int upLeft) {
        int p = left + up - upLeft;
        int pa = Math.Abs(p - left);
        int pb = Math.Abs(p - up);
        int pc = Math.Abs(p - upLeft);
        if (pa <= pb && pa <= pc) return left;
        return pb <= pc ? up : upLeft;
    }

    private static bool TryBuildImageStream(PageImage img, out PdfImageStream image, out string? unsupportedReason) {
        if (img.PreparedStream != null) {
            image = img.PreparedStream.CloneForWrite();
            unsupportedReason = null;
            return true;
        }

        return TryBuildImageStream(img.Data, img.Info, img.W, img.H, out image, out unsupportedReason);
    }

    private static bool SameImageStream(PdfImageStream a, PdfImageStream b) =>
        a.PixelWidth == b.PixelWidth &&
        a.PixelHeight == b.PixelHeight &&
        string.Equals(a.DictionarySuffix, b.DictionarySuffix, StringComparison.Ordinal) &&
        BytesEqual(a.Data, b.Data) &&
        (a.IccProfile == null ? b.IccProfile == null : b.IccProfile != null && BytesEqual(a.IccProfile, b.IccProfile)) &&
        (a.SoftMask == null ? b.SoftMask == null : b.SoftMask != null && SameImageStream(a.SoftMask, b.SoftMask));

    private static void AddImageXObjectToHashIndex(
        Dictionary<string, List<(PdfImageStream Stream, int Id)>> index,
        string key,
        PdfImageStream stream,
        int id) {
        if (!index.TryGetValue(key, out List<(PdfImageStream Stream, int Id)>? matches)) {
            matches = new List<(PdfImageStream Stream, int Id)>();
            index.Add(key, matches);
        }

        matches.Add((stream, id));
    }

    private static string BuildImageXObjectCacheKey(PdfImageStream image) {
        using var hash = System.Security.Cryptography.SHA256.Create();
        AppendImageStreamHash(hash, image);
        hash.TransformFinalBlock(Array.Empty<byte>(), 0, 0);
        return OfficeRuntimeCompatibility.ToLowerHexString(hash.Hash ?? Array.Empty<byte>());
    }

    private static void AppendImageStreamHash(System.Security.Cryptography.HashAlgorithm hash, PdfImageStream image) {
        AppendHashInt(hash, image.PixelWidth);
        AppendHashInt(hash, image.PixelHeight);
        AppendHashString(hash, image.DictionarySuffix);
        AppendHashBytes(hash, image.Data);
        AppendHashBytes(hash, image.IccProfile ?? Array.Empty<byte>());
        if (image.SoftMask == null) {
            AppendHashByte(hash, 0);
            return;
        }

        AppendHashByte(hash, 1);
        AppendImageStreamHash(hash, image.SoftMask);
    }

    private static void AppendHashString(System.Security.Cryptography.HashAlgorithm hash, string value) =>
        AppendHashBytes(hash, Encoding.UTF8.GetBytes(value ?? string.Empty));

    private static void AppendHashByte(System.Security.Cryptography.HashAlgorithm hash, byte value) =>
        AppendHashBytes(hash, new[] { value });

    private static void AppendHashInt(System.Security.Cryptography.HashAlgorithm hash, int value) {
        byte[] bytes = new byte[] {
            (byte)((value >> 24) & 0xFF),
            (byte)((value >> 16) & 0xFF),
            (byte)((value >> 8) & 0xFF),
            (byte)(value & 0xFF)
        };
        AppendHashBytes(hash, bytes);
    }

    private static bool BytesEqual(byte[] a, byte[] b) {
        if (ReferenceEquals(a, b)) return true;
        if (a.Length != b.Length) return false;
#if NET6_0_OR_GREATER
        return a.AsSpan().SequenceEqual(b);
#else
        for (int i = 0; i < a.Length; i++) {
            if (a[i] != b[i]) return false;
        }
        return true;
#endif
    }

    private static void AppendHashBytes(System.Security.Cryptography.HashAlgorithm hash, byte[] data) {
        AppendHashLength(hash, data.Length);
        if (data.Length > 0) {
            hash.TransformBlock(data, 0, data.Length, data, 0);
        }
    }

    private static void AppendHashLength(System.Security.Cryptography.HashAlgorithm hash, int length) {
        byte[] bytes = new byte[] {
            (byte)((length >> 24) & 0xFF),
            (byte)((length >> 16) & 0xFF),
            (byte)((length >> 8) & 0xFF),
            (byte)(length & 0xFF)
        };
        hash.TransformBlock(bytes, 0, bytes.Length, bytes, 0);
    }

    internal static bool TryBuildImageStream(byte[] data, OfficeImageInfo info, double fallbackWidth, double fallbackHeight, out PdfImageStream image, out string? unsupportedReason) =>
        TryBuildImageStream(data, info, fallbackWidth, fallbackHeight, CancellationToken.None, out image, out unsupportedReason);

    internal static bool TryBuildImageStream(
        PdfDocument.PreparedImage prepared,
        double fallbackWidth,
        double fallbackHeight,
        out PdfImageStream image,
        out string? unsupportedReason) =>
        TryBuildImageStream(prepared, fallbackWidth, fallbackHeight, CancellationToken.None, out image, out unsupportedReason);

    internal static bool TryBuildImageStream(
        PdfDocument.PreparedImage prepared,
        double fallbackWidth,
        double fallbackHeight,
        CancellationToken cancellationToken,
        out PdfImageStream image,
        out string? unsupportedReason) {
        cancellationToken.ThrowIfCancellationRequested();
        if (prepared.PreparedStream != null) {
            image = prepared.PreparedStream.CloneForWrite();
            unsupportedReason = null;
            return true;
        }

        return TryBuildImageStream(
            prepared.Data,
            prepared.Info,
            fallbackWidth,
            fallbackHeight,
            cancellationToken,
            out image,
            out unsupportedReason);
    }

    internal static PdfImageStream CreatePreparedJpegStream(
        byte[] data,
        OfficeImageInfo info,
        int componentCount,
        CancellationToken cancellationToken = default) {
        string colorSpace = componentCount == 1 ? "/DeviceGray" : "/DeviceRGB";
        var image = new PdfImageStream {
            Data = data,
            PixelWidth = info.Width,
            PixelHeight = info.Height,
            DictionarySuffix = " /ColorSpace " + colorSpace + " /BitsPerComponent 8 /Filter /DCTDecode"
        };
        AttachImageIccProfile(data, OfficeImageFormat.Jpeg, image, componentCount == 1 ? 1 : 3, cancellationToken);
        return image;
    }

    internal static bool TryBuildImageStream(
        byte[] data,
        OfficeImageInfo info,
        double fallbackWidth,
        double fallbackHeight,
        CancellationToken cancellationToken,
        out PdfImageStream image,
        out string? unsupportedReason) {
        cancellationToken.ThrowIfCancellationRequested();
        unsupportedReason = null;

        if (info.Format == OfficeImageFormat.Png) {
            if (!TryGetPngImageData(data, cancellationToken, out image, out unsupportedReason)) return false;
            image.Orientation = OfficeImageMetadataInspector.Inspect(data, info.Format, 0L, cancellationToken).Orientation;
            return true;
        }

        OfficeImageInfo storedInfo = OfficeImageReader.TryIdentify(data, null, cancellationToken, out OfficeImageInfo identified)
            ? identified : info;
        int pixelWidth = storedInfo.Width > 0 ? storedInfo.Width : Math.Max(1, (int)Math.Round(fallbackWidth));
        int pixelHeight = storedInfo.Height > 0 ? storedInfo.Height : Math.Max(1, (int)Math.Round(fallbackHeight));
        string colorSpace = "/DeviceRGB";
        if (TryGetJpegComponentCount(data, cancellationToken, out int componentCount)) {
            if (componentCount == 1) colorSpace = "/DeviceGray";
            else if (componentCount == 4) colorSpace = "/DeviceCMYK";
            else if (componentCount != 3) {
                unsupportedReason = "JPEG component count is not supported for PDF embedding.";
                image = new PdfImageStream();
                return false;
            }
        }
        image = new PdfImageStream {
            Data = data,
            PixelWidth = pixelWidth,
            PixelHeight = pixelHeight,
            Orientation = OfficeImageMetadataInspector.Inspect(data, OfficeImageFormat.Jpeg, 0L, cancellationToken).Orientation,
            DictionarySuffix = " /ColorSpace " + colorSpace + " /BitsPerComponent 8 /Filter /DCTDecode"
        };
        cancellationToken.ThrowIfCancellationRequested();
        AttachImageIccProfile(data, OfficeImageFormat.Jpeg, image,
            colorSpace == "/DeviceGray" ? 1 : colorSpace == "/DeviceCMYK" ? 4 : 3, cancellationToken);
        return true;
    }

    private static void CheckPngLoopCancellation(PngRowLoopKind kind, int index, CancellationToken cancellationToken) {
        if ((index & 0xFFF) != 0) return;
        PngRowLoopObserver.Value?.Invoke(kind, index);
        cancellationToken.ThrowIfCancellationRequested();
    }

    internal static Action<PngRowLoopKind, int>? PngRowLoopObserverForTesting {
        get => PngRowLoopObserver.Value;
        set => PngRowLoopObserver.Value = value;
    }

    internal static string BuildImageObjectDictionary(PdfImageStream image, int? softMaskObjectId = null) {
        return PdfImageXObjectDictionaryBuilder.BuildStreamDictionary(image, softMaskObjectId);
    }

    internal static PdfStream BuildImageXObject(PdfImageStream image, int? softMaskObjectNumber = null) {
        return PdfImageXObjectDictionaryBuilder.BuildStreamObject(PrepareImageStreamForVersion(image, PdfFileVersion.Pdf14), softMaskObjectNumber);
    }

    private static bool IsPngChunkCrcValid(byte[] data, int chunkOffset, int chunkLength, CancellationToken cancellationToken) {
        long crcOffsetLong = (long)chunkOffset + 8L + chunkLength;
        if (crcOffsetLong < 0 || crcOffsetLong + 4L > data.Length) {
            return false;
        }

        int crcOffset = (int)crcOffsetLong;
        uint expectedCrc = ReadUInt32BigEndian(data, crcOffset);
        uint actualCrc = Crc32(data, chunkOffset + 4, chunkLength + 4, cancellationToken);
        return expectedCrc == actualCrc;
    }

    private static uint Crc32(byte[] data, int offset, int length, CancellationToken cancellationToken) {
        const int Chunk = 0x1000;
        uint crc = OfficeCrc32.Begin();
        for (int i = 0; i < length; i += Chunk) {
            CheckPngLoopCancellation(PngRowLoopKind.CrcValidation, i, cancellationToken);
            crc = OfficeCrc32.Append(crc, data, offset + i, Math.Min(Chunk, length - i));
        }

        cancellationToken.ThrowIfCancellationRequested();
        return OfficeCrc32.Complete(crc);
    }

    private static uint ReadUInt32BigEndian(byte[] data, int offset) =>
        offset + 4 <= data.Length
            ? ((uint)data[offset] << 24) | ((uint)data[offset + 1] << 16) | ((uint)data[offset + 2] << 8) | data[offset + 3]
            : 0;

    private static bool IsPng(byte[] data) =>
        data.Length >= 8 &&
        data[0] == 137 &&
        data[1] == 80 &&
        data[2] == 78 &&
        data[3] == 71 &&
        data[4] == 13 &&
        data[5] == 10 &&
        data[6] == 26 &&
        data[7] == 10;

    private static int ReadInt32BigEndian(byte[] data, int offset) =>
        offset + 4 <= data.Length
            ? (data[offset] << 24) | (data[offset + 1] << 16) | (data[offset + 2] << 8) | data[offset + 3]
            : 0;
}

internal enum PngRowLoopKind {
    TransparencySplit,
    PackedGrayscale,
    IndexedExpansion,
    AlphaSplit,
    Unfilter,
    SixteenBitExpansion,
    Adam7PackedCopy,
    Adam7ByteCopy,
    CrcValidation
}
