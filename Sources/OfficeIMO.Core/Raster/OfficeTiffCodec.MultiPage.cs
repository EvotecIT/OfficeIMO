using OfficeIMO.Core.Internal;

namespace OfficeIMO.Drawing;

internal static partial class OfficeTiffCodec {
    /// <summary>Encodes one or more RGBA pages as a bounded classic TIFF IFD chain.</summary>
    public static byte[] EncodePages(
        IReadOnlyList<OfficeRasterImage> pages,
        OfficeTiffEncodeOptions? options = null) => EncodePages(pages, options, CancellationToken.None);

    /// <summary>Encodes bounded TIFF pages while observing cancellation during planning, compression, and copying.</summary>
    public static byte[] EncodePages(IReadOnlyList<OfficeRasterImage> pages,
        OfficeTiffEncodeOptions? options, CancellationToken cancellationToken) => EncodePages(pages, options, cancellationToken, OfficeRasterGuards.MaxEncodedBytes, 0L);

    internal static byte[] EncodePages(IReadOnlyList<OfficeRasterImage> pages,
        OfficeTiffEncodeOptions? options, CancellationToken cancellationToken, long maximumEncodedBytes, long additionallyRetainedBytes) {
        ArgumentNullException.ThrowIfNull(pages);
        if (pages.Count < 1 || pages.Count > 1024) throw new ArgumentOutOfRangeException(nameof(pages));
        cancellationToken.ThrowIfCancellationRequested();
        OfficeTiffEncodeOptions effective = options ?? new OfficeTiffEncodeOptions();
        ValidateOptions(effective);

        long totalPixels = 0;
        for (int index = 0; index < pages.Count; index++) {
            cancellationToken.ThrowIfCancellationRequested();
            OfficeRasterImage page = pages[index] ?? throw new ArgumentException("TIFF pages cannot contain null images.", nameof(pages));
            totalPixels = checked(totalPixels + (long)page.Width * page.Height);
            if (totalPixels > OfficeRasterGuards.MaxPixels) {
                throw new ArgumentException("TIFF pages exceed the aggregate decoded-pixel limit.", nameof(pages));
            }
        }

        int entryCount = GetEncodingEntryCount(effective);
        int ifdBlockLength = 2 + entryCount * 12 + 4 + GetEncodingSampleBytes(effective) + (effective.WriteResolution ? 16 : 0);
        // All pages refer to one copy of the profile.
        long profileOffset = checked(8L + (long)pages.Count * ifdBlockLength);
        long headerLength = checked(profileOffset + GetEncodingProfileBytes(effective));
        long sourceBytes = checked(totalPixels * 4L + additionallyRetainedBytes + pages.Count * 64L);
        var strips = new byte[pages.Count][];
        long stripBytes = 0;
        long retainedStripBytes = 0;
        for (int index = 0; index < pages.Count; index++) {
            cancellationToken.ThrowIfCancellationRequested();
            OfficeRasterImage page = pages[index];
            long pendingAllocationBytes = EstimateMultiPageStripEncodingPeak(page, effective, cancellationToken);
            if (!CanBeginMultiPageStripEncoding(sourceBytes, retainedStripBytes, pendingAllocationBytes)) {
                throw new ArgumentException("The multi-page TIFF encoding working set exceeds the managed limit.", nameof(pages));
            }
            byte[] strip = EncodeTiffStrip(pages[index], effective, cancellationToken);
            strips[index] = strip;
            stripBytes = checked(stripBytes + strip.Length);
            if (headerLength + stripBytes > maximumEncodedBytes) {
                throw new ArgumentException("The multi-page TIFF exceeds the encoded-size limit.", nameof(pages));
            }
            if (!ReferenceEquals(strip, pages[index].PixelBuffer)) {
                retainedStripBytes = checked(retainedStripBytes + strip.Length);
            }
            if (!IsMultiPageTiffWorkingSetWithinLimit(
                    sourceBytes,
                    retainedStripBytes,
                    checked(headerLength + stripBytes))) {
                throw new ArgumentException("The multi-page TIFF encoding working set exceeds the managed limit.", nameof(pages));
            }
        }

        int fileLength = OfficeRasterGuards.EnsureOutputBytes(
            checked(headerLength + stripBytes),
            "The multi-page TIFF exceeds the encoded-size limit.");
        var output = new byte[fileLength];
        output[0] = (byte)'I';
        output[1] = (byte)'I';
        WriteUInt16(output, 2, 42);
        WriteUInt32(output, 4, 8);

        effective.ColorProfile?.CopyTo(output, (int)profileOffset);
        int stripOffset = checked((int)headerLength);
        for (int index = 0; index < pages.Count; index++) {
            cancellationToken.ThrowIfCancellationRequested();
            OfficeRasterImage page = pages[index];
            int ifdOffset = checked(8 + index * ifdBlockLength);
            int bitsOffset = checked(ifdOffset + 2 + entryCount * 12 + 4);
            int xResolutionOffset = bitsOffset + GetEncodingSampleBytes(effective);
            int yResolutionOffset = xResolutionOffset + 8;
            int nextIfdOffset = index + 1 < pages.Count ? ifdOffset + ifdBlockLength : 0;
            WritePageIfd(output, ifdOffset, page, effective, stripOffset, strips[index].Length,
                bitsOffset, xResolutionOffset, yResolutionOffset, nextIfdOffset, (int)profileOffset);
            for (int offset = 0; offset < strips[index].Length; offset += 65536) {
                cancellationToken.ThrowIfCancellationRequested();
                Buffer.BlockCopy(strips[index], offset, output, stripOffset + offset, Math.Min(65536, strips[index].Length - offset));
            }
            stripOffset = checked(stripOffset + strips[index].Length);
        }
        cancellationToken.ThrowIfCancellationRequested();
        return output;
    }

    internal static bool IsMultiPageTiffWorkingSetWithinLimit(
        long sourceBytes,
        long retainedStripBytes,
        long outputBytes) {
        if (sourceBytes < 0L || retainedStripBytes < 0L || outputBytes < 0L) return false;
        try {
            return checked(sourceBytes + retainedStripBytes + outputBytes + 64L * 1024L) <=
                   OfficeRasterGuards.MaxDecodedBytes;
        } catch (OverflowException) {
            return false;
        }
    }

    internal static bool CanBeginMultiPageStripEncoding(
        long sourceBytes,
        long retainedStripBytes,
        long pendingAllocationBytes) {
        if (sourceBytes < 0L || retainedStripBytes < 0L || pendingAllocationBytes < 0L) return false;
        try {
            return checked(sourceBytes + retainedStripBytes + pendingAllocationBytes + 64L * 1024L) <=
                   OfficeRasterGuards.MaxDecodedBytes;
        } catch (OverflowException) {
            return false;
        }
    }

    // Pixels that don't compress, with their header and profile, stay within the size limit for reading a file.
    private const long MaximumUnbufferedPixels = 33_000_000L;

    /// <summary>The most pixels a single page can have with these settings, whatever it shows.</summary>
    internal static long GetMaximumPixelCount(OfficeTiffEncodeOptions options) => options.RequestedCompression switch {
        OfficeTiffCompression.None or OfficeTiffCompression.PackBits => MaximumUnbufferedPixels,
        OfficeTiffCompression.CcittGroup4 =>
            (OfficeRasterGuards.MaxDecodedBytes - 64L * 1024L - 64L) / (4L * (1L + GetCompressionWorkFactor(options))),
        _ => OfficeRasterGuards.MaxPixels
    };

    /// <summary>How many times the source size a buffered compression can allocate.</summary>
    private static long GetCompressionWorkFactor(OfficeTiffEncodeOptions options) => options.Compression switch {
        OfficeTiffCompression.CcittGroup4 => 5L,
        OfficeTiffCompression.Lzw => UsesHorizontalPredictor(options) ? 6L : 5L,
        OfficeTiffCompression.Deflate => UsesHorizontalPredictor(options) ? 5L : 4L,
        _ => 0L
    };

    internal static bool IsSinglePageTiffCompressionWorkingSetWithinLimit(
        long sourceBytes,
        OfficeTiffEncodeOptions options) {
        if (options == null || sourceBytes < 0L) return false;
        try {
            long pendingAllocationBytes = checked(sourceBytes * GetCompressionWorkFactor(options) +
                (options.Compression == OfficeTiffCompression.CcittGroup4 ? 64L : 0L));
            return CanBeginMultiPageStripEncoding(sourceBytes, 0L, pendingAllocationBytes);
        } catch (OverflowException) {
            return false;
        }
    }

    private static void EnsureSinglePageCompressionWorkingSet(
        long sourceBytes,
        OfficeTiffEncodeOptions options) {
        if (!IsSinglePageTiffCompressionWorkingSetWithinLimit(sourceBytes, options)) {
            throw new ArgumentException("The TIFF compression working set exceeds the managed limit.", nameof(options));
        }
    }

    private static long EstimateMultiPageStripEncodingPeak(
        OfficeRasterImage page,
        OfficeTiffEncodeOptions options, CancellationToken cancellationToken) {
        long sourceLength = page.PixelBuffer.LongLength;
        return options.Compression switch {
            OfficeTiffCompression.None => 0L,
            OfficeTiffCompression.CcittGroup4 => checked(sourceLength * GetCompressionWorkFactor(options) + 64L),
            OfficeTiffCompression.PackBits => EncodePackBitsRows(
                page.PixelBuffer, checked(page.Width * 4), page.Height, output: null, outputOffset: 0, cancellationToken),
            OfficeTiffCompression.Lzw or OfficeTiffCompression.Deflate => checked(sourceLength * GetCompressionWorkFactor(options)),
            _ => throw new ArgumentOutOfRangeException(nameof(options.Compression))
        };
    }

    /// <summary>Encodes one or more RGBA pages to a caller-owned writable stream.</summary>
    /// <remarks>The destination remains open after encoding.</remarks>
    public static void EncodePagesTo(
        IReadOnlyList<OfficeRasterImage> pages,
        Stream destination,
        OfficeTiffEncodeOptions? options = null) => EncodePagesTo(pages, destination, options, CancellationToken.None);

    /// <summary>Encodes TIFF pages to a writable stream while observing cancellation during encoding and writes.</summary>
    /// <remarks>The destination remains open and may contain partial output after cancellation or an I/O failure.</remarks>
    public static void EncodePagesTo(IReadOnlyList<OfficeRasterImage> pages, Stream destination,
        OfficeTiffEncodeOptions? options, CancellationToken cancellationToken) {
        OfficeRasterOutput.EnsureWritable(destination);
        byte[] encoded = EncodePages(pages, options, cancellationToken);
        for (int offset = 0; offset < encoded.Length; offset += 65536) {
            cancellationToken.ThrowIfCancellationRequested();
            destination.Write(encoded, offset, Math.Min(65536, encoded.Length - offset));
        }
        cancellationToken.ThrowIfCancellationRequested();
    }

    private static byte[] EncodeTiffStrip(OfficeRasterImage image, OfficeTiffEncodeOptions options, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        byte[] pixels = image.PixelBuffer;
        switch (options.Compression) {
            case OfficeTiffCompression.None:
                return pixels;
            case OfficeTiffCompression.CcittGroup4:
                return OfficeFaxEncoder.EncodeGroup4(image, cancellationToken);
            case OfficeTiffCompression.Lzw:
                using (TiffLzwBitWriter lzw = EncodeTiffLzw(pixels, image.Width, image.Height, options, cancellationToken)) {
                    return lzw.ToArray();
                }
            case OfficeTiffCompression.PackBits:
                int length = EncodePackBitsRows(pixels, image.Width * 4, image.Height, null, 0, cancellationToken);
                var packed = new byte[length];
                if (EncodePackBitsRows(pixels, image.Width * 4, image.Height, packed, 0, cancellationToken) != length) {
                    throw new InvalidOperationException("TIFF PackBits length changed while encoding.");
                }
                return packed;
            case OfficeTiffCompression.Deflate:
                return OfficeZlibCodec.Compress(
                    PrepareTiffCompressionInput(pixels, image.Width, image.Height, options, cancellationToken), cancellationToken);
            default:
                throw new ArgumentOutOfRangeException(nameof(options.Compression));
        }
    }

    private static int GetEncodingEntryCount(OfficeTiffEncodeOptions options) =>
        BaseEntryCount - (options.WriteResolution ? 0 : 3) + (UsesHorizontalPredictor(options) ? 1 : 0) + (options.ColorProfile != null ? 1 : 0);

    /// <summary>The profile, padded to the even offset TIFF asks for.</summary>
    private static int GetEncodingProfileBytes(OfficeTiffEncodeOptions options) =>
        options.ColorProfile is { } profile ? checked((profile.Length + 1) & ~1) : 0;

    private static int GetEncodingSampleBytes(OfficeTiffEncodeOptions options) =>
        options.Compression == OfficeTiffCompression.CcittGroup4 ? 0 : 8;

    private static void WritePageIfd(
        byte[] output,
        int ifdOffset,
        OfficeRasterImage image,
        OfficeTiffEncodeOptions options,
        int stripOffset,
        int stripLength,
        int bitsOffset,
        int xResolutionOffset,
        int yResolutionOffset,
        int nextIfdOffset,
        int profileOffset,
        int stripCount = 1,
        int rowsPerStrip = 0) {
        bool writePredictor = UsesHorizontalPredictor(options);
        bool bilevel = options.Compression == OfficeTiffCompression.CcittGroup4;
        int entryCount = GetEncodingEntryCount(options);
        WriteUInt16(output, ifdOffset, entryCount);
        int entry = ifdOffset + 2;
        WriteEntry(output, ref entry, 256, 4, 1, image.Width);
        WriteEntry(output, ref entry, 257, 4, 1, image.Height);
        if (bilevel) WriteShortEntry(output, ref entry, 258, 1);
        else WriteEntry(output, ref entry, 258, 3, 4, bitsOffset);
        WriteShortEntry(output, ref entry, 259, (int)options.Compression);
        WriteShortEntry(output, ref entry, 262, bilevel ? 0 : 2);
        WriteEntry(output, ref entry, 273, 4, stripCount, stripOffset);
        WriteShortEntry(output, ref entry, 274, 1);
        WriteShortEntry(output, ref entry, 277, bilevel ? 1 : 4);
        WriteEntry(output, ref entry, 278, 4, 1, stripCount == 1 ? image.Height : rowsPerStrip);
        WriteEntry(output, ref entry, 279, 4, stripCount, stripLength);
        if (options.WriteResolution) {
            WriteEntry(output, ref entry, 282, 5, 1, xResolutionOffset);
            WriteEntry(output, ref entry, 283, 5, 1, yResolutionOffset);
        }
        WriteShortEntry(output, ref entry, 284, 1);
        GetEncodingResolution(options, out double resolutionX, out double resolutionY, out int resolutionUnit);
        if (bilevel) WriteEntry(output, ref entry, 293, 4, 1, 0);
        if (options.WriteResolution) WriteShortEntry(output, ref entry, 296, resolutionUnit);
        if (writePredictor) WriteShortEntry(output, ref entry, 317, (int)options.Predictor);
        if (!bilevel) WriteShortEntry(output, ref entry, 338, 2);
        if (options.ColorProfile is { } profile) WriteEntry(output, ref entry, 34675, 7, profile.Length, profileOffset);
        WriteUInt32(output, entry, nextIfdOffset);
        if (!bilevel) for (int sample = 0; sample < 4; sample++) WriteUInt16(output, bitsOffset + sample * 2, 8);
        if (options.WriteResolution) {
            WriteRational(output, xResolutionOffset, resolutionX);
            WriteRational(output, yResolutionOffset, resolutionY);
        }
    }
}
