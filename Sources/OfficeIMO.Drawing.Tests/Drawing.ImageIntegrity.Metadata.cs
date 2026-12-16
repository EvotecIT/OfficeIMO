using System.Text;
using OfficeIMO.Core.Internal;
using OfficeIMO.Drawing;
using Xunit;

namespace OfficeIMO.Tests;

public partial class DrawingTests {
    [Fact]
    public void PngDecodePreservesEncodedChannelsWithoutClaimingGammaConversion() {
        byte[] png = EncodeUntaggedMetadataPng(new OfficeRasterImage(40, 30, OfficeColor.FromRgb(128, 128, 128)));
        byte[] gamma = new byte[4];
        WriteBigEndianInt32(gamma, 0, 100000);
        byte[] linear = InsertPngChunkBefore(png, "IDAT", "gAMA", gamma);
        Assert.True(OfficeRasterImageDecoder.TryDecode(linear, out OfficeRasterImage? decoded));
        Assert.Equal(OfficeColor.FromRgb(128, 128, 128), decoded!.GetPixel(20, 15));
        string? output = Environment.GetEnvironmentVariable("OFFICEIMO_RASTER_CONFORMANCE_ARTIFACTS");
        if (!string.IsNullOrWhiteSpace(output)) {
            System.IO.Directory.CreateDirectory(output);
            System.IO.File.WriteAllBytes(System.IO.Path.Combine(output, "linear-gamma-source.png"), linear);
            System.IO.File.WriteAllBytes(System.IO.Path.Combine(output, "linear-gamma-decoded.png"), OfficePngWriter.Encode(decoded));
        }
    }

    [Fact]
    public void PngMetadataInspectorMatchesOnlyTheExactInternationalTextXmpKeyword() {
        byte[] png = EncodeUntaggedMetadataPng(new OfficeRasterImage(1, 1, OfficeColor.White));
        byte[] ordinaryInternationalText = Encoding.ASCII.GetBytes("Comment")
            .Concat(new byte[] { 0, 0, 0, 0 })
            .Concat(Encoding.ASCII.GetBytes("XML:com.adobe.xmp"))
            .Concat(new byte[] { 0 })
            .Concat(Encoding.UTF8.GetBytes("ordinary text"))
            .ToArray();
        byte[] withComment = InsertPngChunkBefore(
            png,
            "IDAT",
            "iTXt",
            ordinaryInternationalText);
        OfficeImageMetadataSnapshot commentMetadata = OfficeImageMetadataInspector.Inspect(
            withComment,
            OfficeImageFormat.Png);

        Assert.Equal(OfficeImageMetadataKinds.Comments,
            commentMetadata.Kinds & (OfficeImageMetadataKinds.Comments | OfficeImageMetadataKinds.Xmp));
    }

    [Theory]
    [InlineData("tEXt")]
    [InlineData("zTXt")]
    [InlineData("iTXt")]
    public void PngMetadataInspectorRecognizesExactXmpKeywordAcrossTextCarriers(string chunkType) {
        byte[] png = EncodeUntaggedMetadataPng(new OfficeRasterImage(2, 2, OfficeColor.White));
        byte[] xmp = Encoding.UTF8.GetBytes("<x:xmpmeta/>");
        byte[] payload = CreatePngTextPayload(chunkType, "XML:com.adobe.xmp", xmp);
        byte[] withXmp = InsertPngChunkBefore(png, "IDAT", chunkType, payload);

        OfficeImageMetadataSnapshot metadata = OfficeImageMetadataInspector.Inspect(
            withXmp,
            OfficeImageFormat.Png);

        Assert.Equal(OfficeImageMetadataKinds.Xmp,
            metadata.Kinds & (OfficeImageMetadataKinds.Comments | OfficeImageMetadataKinds.Xmp));
    }

    [Fact]
    public void PngXmpClassificationFeedsSelectiveCopyLossReporting() {
        byte[] png = EncodeUntaggedMetadataPng(new OfficeRasterImage(2, 2, OfficeColor.White));
        byte[] withXmp = InsertPngChunkBefore(
            png,
            "IDAT",
            "tEXt",
            CreatePngTextPayload("tEXt", "XML:com.adobe.xmp", Encoding.ASCII.GetBytes("<x:xmpmeta/>")));

        OfficeImageOptimizationResult result = OfficeImageOptimizer.Optimize(
            withXmp,
            new OfficeImageOptimizationRequest(1, 1) {
                OutputFormat = OfficeImageFormat.Png,
                KeepOriginalWhenNotSmaller = false,
                MetadataPolicy = OfficeImageMetadataPolicy.SelectiveCopy,
                MetadataSelection = OfficeImageMetadataKinds.Xmp
            });

        Assert.Equal(OfficeImageMetadataKinds.Xmp, result.Metadata.SourceKinds);
        Assert.Equal(OfficeImageMetadataKinds.Xmp, result.Metadata.Requested);
        Assert.Equal(OfficeImageMetadataKinds.Xmp, result.Metadata.Lost);
        OfficeConversionReport report = result.Metadata;
        OfficeDiagnostic diagnostic = Assert.Single(report.Diagnostics);
        Assert.True(report.HasLoss);
        Assert.Equal(OfficeConversionLossKind.Omission, diagnostic.LossKind);
        Assert.Equal("IMAGE_METADATA_XMP_LOST", diagnostic.Code);
        Assert.Equal("Xmp", diagnostic.Location);
        Assert.ThrowsAny<OfficeConversionException>(report.ThrowIfLoss);
    }

    // Metadata-carrier fixtures start from untagged RGBA samples so each test
    // supplies its own color declaration rather than duplicating encoder defaults.
    private static byte[] EncodeUntaggedMetadataPng(OfficeRasterImage image) {
        byte[] pixels = image.GetPixels();
        int stride = image.Width * 4;
        var rows = new byte[(stride + 1) * image.Height];
        for (int y = 0; y < image.Height; y++)
            Buffer.BlockCopy(pixels, y * stride, rows, y * (stride + 1) + 1, stride);
        return OfficePngWriter.EncodeScanlines(image.Width, image.Height, 8, 6, rows);
    }

    private static byte[] CreatePngTextPayload(string chunkType, string keyword, byte[] text) {
        byte[] prefix = Encoding.ASCII.GetBytes(keyword).Concat(new byte[] { 0 }).ToArray();
        if (chunkType == "tEXt") return prefix.Concat(text).ToArray();
        if (chunkType == "zTXt") {
            return prefix.Concat(new byte[] { 0 }).Concat(OfficeZlibCodec.Compress(text)).ToArray();
        }
        return prefix.Concat(new byte[] { 0, 0, 0, 0 }).Concat(text).ToArray();
    }

    [Fact]
    public void PngContainerRequiresOnePositiveGammaChunkBeforePaletteAndImageData() {
        byte[] png = EncodeUntaggedMetadataPng(new OfficeRasterImage(1, 1, OfficeColor.White));
        byte[] gamma = { 0, 0, 0xB1, 0x8F };
        byte[] withGamma = InsertPngChunkBefore(png, "IDAT", "gAMA", gamma);
        byte[] duplicate = InsertPngChunkBefore(withGamma, "IDAT", "gAMA", gamma);
        byte[] misplaced = InsertPngChunkBefore(png, "IEND", "gAMA", gamma);
        byte[] zero = InsertPngChunkBefore(png, "IDAT", "gAMA", new byte[4]);
        byte[] wrongLength = InsertPngChunkBefore(png, "IDAT", "gAMA", new byte[3]);
        byte[] maximum = InsertPngChunkBefore(png, "IDAT", "gAMA", new byte[] { 0x7F, 0xFF, 0xFF, 0xFF });
        byte[] outOfRange = InsertPngChunkBefore(png, "IDAT", "gAMA", new byte[] { 0x80, 0, 0, 0 });

        Assert.True(OfficeImageReader.TryValidateContent(withGamma, "gamma.png", out _));
        Assert.False(OfficeImageReader.TryValidateContent(duplicate, "duplicate-gamma.png", out _));
        Assert.False(OfficeImageReader.TryValidateContent(misplaced, "misplaced-gamma.png", out _));
        Assert.False(OfficeImageReader.TryValidateContent(zero, "zero-gamma.png", out _));
        Assert.False(OfficeImageReader.TryValidateContent(wrongLength, "short-gamma.png", out _));
        Assert.True(OfficeImageReader.TryValidateContent(maximum, "maximum-gamma.png", out _));
        Assert.False(OfficeImageReader.TryValidateContent(outOfRange, "out-of-range-gamma.png", out _));
    }

    [Fact]
    public void PngContainerRequiresOneCompleteChromaticitiesChunkBeforePaletteAndImageData() {
        byte[] png = EncodeUntaggedMetadataPng(new OfficeRasterImage(1, 1, OfficeColor.White));
        byte[] chromaticities = new byte[32];
        int[] coordinates = { 31270, 32900, 64000, 33000, 30000, 60000, 15000, 6000 };
        for (int index = 0; index < coordinates.Length; index++) {
            WriteBigEndianInt32(chromaticities, index * 4, coordinates[index]);
        }
        byte[] withChromaticities = InsertPngChunkBefore(png, "IDAT", "cHRM", chromaticities);
        byte[] duplicate = InsertPngChunkBefore(withChromaticities, "IDAT", "cHRM", chromaticities);
        byte[] misplaced = InsertPngChunkBefore(png, "IEND", "cHRM", chromaticities);
        byte[] wrongLength = InsertPngChunkBefore(png, "IDAT", "cHRM", new byte[31]);
        byte[] outOfIntegerRange = (byte[])chromaticities.Clone();
        WriteBigEndianInt32(outOfIntegerRange, 0, unchecked((int)0xFFFFFFFF));
        byte[] impossiblePair = (byte[])chromaticities.Clone();
        WriteBigEndianInt32(impossiblePair, 0, 80000);
        WriteBigEndianInt32(impossiblePair, 4, 30000);
        byte[] zeroWhiteY = (byte[])chromaticities.Clone();
        WriteBigEndianInt32(zeroWhiteY, 4, 0);

        Assert.True(OfficeImageReader.TryValidateContent(withChromaticities, "chromaticities.png", out _));
        Assert.False(OfficeImageReader.TryValidateContent(duplicate, "duplicate-chromaticities.png", out _));
        Assert.False(OfficeImageReader.TryValidateContent(misplaced, "misplaced-chromaticities.png", out _));
        Assert.False(OfficeImageReader.TryValidateContent(wrongLength, "short-chromaticities.png", out _));
        Assert.False(OfficeImageReader.TryValidateContent(
            InsertPngChunkBefore(png, "IDAT", "cHRM", outOfIntegerRange),
            "large-chromaticities.png",
            out _));
        Assert.False(OfficeImageReader.TryValidateContent(
            InsertPngChunkBefore(png, "IDAT", "cHRM", impossiblePair),
            "impossible-chromaticities.png",
            out _));
        Assert.False(OfficeImageReader.TryValidateContent(
            InsertPngChunkBefore(png, "IDAT", "cHRM", zeroWhiteY),
            "zero-white-y.png",
            out _));
    }

    [Fact]
    public void PngStandardRgbRequiresCanonicalGammaAndChromaticitiesInEitherOrder() {
        byte[] png = EncodeUntaggedMetadataPng(new OfficeRasterImage(1, 1, OfficeColor.White));
        byte[] standardGamma = { 0, 0, 0xB1, 0x8F };
        byte[] otherGamma = { 0, 0, 0xB1, 0x90 };
        byte[] standardChromaticities = new byte[32];
        int[] coordinates = { 31270, 32900, 64000, 33000, 30000, 60000, 15000, 6000 };
        for (int index = 0; index < coordinates.Length; index++) {
            WriteBigEndianInt32(standardChromaticities, index * 4, coordinates[index]);
        }
        byte[] otherChromaticities = (byte[])standardChromaticities.Clone();
        WriteBigEndianInt32(otherChromaticities, 0, coordinates[0] + 1);

        byte[] canonical = InsertPngChunkBefore(
            InsertPngChunkBefore(
                InsertPngChunkBefore(png, "IDAT", "gAMA", standardGamma),
                "IDAT", "cHRM", standardChromaticities),
            "IDAT", "sRGB", new byte[] { 0 });
        byte[] nonCanonicalBefore = InsertPngChunkBefore(
            InsertPngChunkBefore(png, "IDAT", "gAMA", otherGamma),
            "IDAT", "sRGB", new byte[] { 0 });
        byte[] nonCanonicalAfter = InsertPngChunkBefore(
            InsertPngChunkBefore(png, "IDAT", "sRGB", new byte[] { 0 }),
            "IDAT", "cHRM", otherChromaticities);

        Assert.True(OfficeImageReader.TryValidateContent(canonical, "canonical-srgb.png", out _));
        Assert.False(OfficeImageReader.TryValidateContent(nonCanonicalBefore, "noncanonical-gamma.png", out _));
        Assert.False(OfficeImageReader.TryValidateContent(nonCanonicalAfter, "noncanonical-chromaticities.png", out _));
    }

    [Fact]
    public void PngContainerValidatesSignificantBitsBackgroundAndPaletteHistogramMetadata() {
        // These chunks specifically describe eight-bit RGBA samples.
        byte[] png = OfficePngWriter.EncodeScanlines(1, 1, 8, 6, new byte[] { 0, 255, 255, 255, 255 });
        byte[] withSignificantBits = InsertPngChunkBefore(
            png, "IDAT", "sBIT", new byte[] { 8, 8, 8, 8 });
        byte[] invalidSignificantBits = InsertPngChunkBefore(
            png, "IDAT", "sBIT", new byte[] { 9, 8, 8, 8 });
        byte[] withBackground = InsertPngChunkBefore(
            png, "IDAT", "bKGD", new byte[] { 0, 0xFF, 0, 0xFF, 0, 0xFF });
        byte[] invalidBackground = InsertPngChunkBefore(
            png, "IDAT", "bKGD", new byte[] { 0, 0xFF });
        byte[] histogramWithoutPalette = InsertPngChunkBefore(
            png, "IDAT", "hIST", new byte[] { 0, 1 });

        Assert.True(OfficeImageReader.TryValidateContent(withSignificantBits, "significant-bits.png", out _));
        Assert.False(OfficeImageReader.TryValidateContent(invalidSignificantBits, "invalid-significant-bits.png", out _));
        Assert.True(OfficeImageReader.TryValidateContent(withBackground, "background.png", out _));
        Assert.False(OfficeImageReader.TryValidateContent(invalidBackground, "invalid-background.png", out _));
        Assert.False(OfficeImageReader.TryValidateContent(histogramWithoutPalette, "histogram.png", out _));
    }

    [Fact]
    public void PngContainerRequiresOneWellFormedIccProfileBeforePaletteAndImageData() {
        byte[] png = EncodeUntaggedMetadataPng(new OfficeRasterImage(1, 1, OfficeColor.White));
        byte[] compressedProfile = OfficeZlibCodec.Compress(CreateMinimalIccProfile());
        byte[] profile = new byte[] { (byte)'P', (byte)'r', (byte)'o', (byte)'f', (byte)'i', (byte)'l', (byte)'e', 0, 0 }
            .Concat(compressedProfile)
            .ToArray();
        byte[] withProfile = InsertPngChunkBefore(png, "IDAT", "iCCP", profile);
        byte[] duplicate = InsertPngChunkBefore(withProfile, "IDAT", "iCCP", profile);
        byte[] misplaced = InsertPngChunkBefore(png, "IEND", "iCCP", profile);
        byte[] withStandardRgb = InsertPngChunkBefore(png, "IDAT", "sRGB", new byte[] { 0 });
        byte[] conflictingColorProfiles = InsertPngChunkBefore(withStandardRgb, "IDAT", "iCCP", profile);
        byte[] invalidName = InsertPngChunkBefore(
            png,
            "IDAT",
            "iCCP",
            new byte[] { (byte)' ', 0, 0 }.Concat(compressedProfile).ToArray());
        byte[] invalidMethod = (byte[])profile.Clone();
        invalidMethod[8] = 1;
        invalidMethod = InsertPngChunkBefore(png, "IDAT", "iCCP", invalidMethod);
        byte[] invalidStream = (byte[])profile.Clone();
        invalidStream[invalidStream.Length - 1] ^= 0x01;
        invalidStream = InsertPngChunkBefore(png, "IDAT", "iCCP", invalidStream);
        byte[] malformedProfile = CreateMinimalIccProfile();
        malformedProfile[36] = (byte)'X';
        byte[] malformedPayload = new byte[] { (byte)'P', (byte)'r', (byte)'o', (byte)'f', (byte)'i', (byte)'l', (byte)'e', 0, 0 }
            .Concat(OfficeZlibCodec.Compress(malformedProfile))
            .ToArray();

        Assert.True(OfficeImageReader.TryValidateContent(withProfile, "profile.png", out _));
        Assert.False(OfficeImageReader.TryValidateContent(duplicate, "duplicate-profile.png", out _));
        Assert.False(OfficeImageReader.TryValidateContent(misplaced, "misplaced-profile.png", out _));
        Assert.False(OfficeImageReader.TryValidateContent(conflictingColorProfiles, "conflicting-profiles.png", out _));
        Assert.False(OfficeImageReader.TryValidateContent(invalidName, "invalid-name.png", out _));
        Assert.False(OfficeImageReader.TryValidateContent(invalidMethod, "invalid-method.png", out _));
        Assert.False(OfficeImageReader.TryValidateContent(invalidStream, "invalid-stream.png", out _));
        Assert.False(OfficeImageReader.TryValidateContent(
            InsertPngChunkBefore(png, "IDAT", "iCCP", malformedPayload),
            "malformed-profile.png",
            out _));
    }

    [Fact]
    public void PngContainerRequiresOneStructurallyValidExifTiffPayload() {
        byte[] png = EncodeUntaggedMetadataPng(new OfficeRasterImage(1, 1, OfficeColor.White));
        byte[] exif = {
            (byte)'I', (byte)'I', 42, 0, 8, 0, 0, 0,
            0, 0,
            0, 0, 0, 0
        };
        byte[] withExif = InsertPngChunkBefore(png, "IDAT", "eXIf", exif);
        byte[] duplicate = InsertPngChunkBefore(withExif, "IEND", "eXIf", exif);
        byte[] badOffset = (byte[])exif.Clone();
        badOffset[4] = 0x40;
        byte[] malformed = InsertPngChunkBefore(png, "IDAT", "eXIf", badOffset);

        Assert.True(OfficeImageReader.TryValidateContent(withExif, "exif.png", out _));
        Assert.False(OfficeImageReader.TryValidateContent(duplicate, "duplicate-exif.png", out _));
        Assert.False(OfficeImageReader.TryValidateContent(malformed, "malformed-exif.png", out _));
        Assert.False(OfficeImageReader.TryValidateContent(
            InsertPngChunkBefore(png, "IDAT", "eXIf", Array.Empty<byte>()),
            "empty-exif.png",
            out _));
    }

    [Fact]
#if DRAWING_PERFORMANCE_EVIDENCE
    [Trait("Category", "Performance")]
    [Trait("Category", "ResourcePerformanceEvidence")]
#endif
    public void PngMetadataInspectionDoesNotRetainLargeExifPayloads() {
        byte[] png = EncodeUntaggedMetadataPng(new OfficeRasterImage(1, 1, OfficeColor.White));
        byte[] minimalTiff = {
            (byte)'I', (byte)'I', 42, 0, 8, 0, 0, 0,
            0, 0,
            0, 0, 0, 0
        };
#if DRAWING_PERFORMANCE_EVIDENCE && NET8_0_OR_GREATER
        var exif = new byte[4 * 1024 * 1024];
#else
        var exif = new byte[minimalTiff.Length];
#endif
        Buffer.BlockCopy(minimalTiff, 0, exif, 0, minimalTiff.Length);
        byte[] withExif = InsertPngChunkBefore(png, "IDAT", "eXIf", exif);

#if DRAWING_PERFORMANCE_EVIDENCE && NET8_0_OR_GREATER
        long before = GC.GetAllocatedBytesForCurrentThread();
#endif
        OfficeImageMetadataSnapshot metadata =
            OfficeImageMetadataInspector.Inspect(withExif, OfficeImageFormat.Png);
#if DRAWING_PERFORMANCE_EVIDENCE && NET8_0_OR_GREATER
        long allocated = GC.GetAllocatedBytesForCurrentThread() - before;
        Assert.InRange(allocated, 0, 128 * 1024);
#endif

        Assert.True(OfficeImageReader.TryValidateContent(withExif, "large-exif.png", out _));
        Assert.Equal(OfficeImageMetadataKinds.Exif, metadata.Kinds & OfficeImageMetadataKinds.Exif);
        Assert.Null(metadata.Exif);
    }

    [Fact]
    public void PngCompressedTextCountsRetainedInputDuringInspection() {
        byte[] png = EncodeUntaggedMetadataPng(new OfficeRasterImage(2, 2, OfficeColor.White));
        byte[] compressed = OfficeZlibCodec.Compress(Encoding.ASCII.GetBytes(new string('x', 768 * 1024)));
        byte[] data = InsertPngChunkBefore(png, "IDAT", "zTXt", Encoding.ASCII.GetBytes("Comment\0\0").Concat(compressed).ToArray());
        var options = new OfficeRasterDecodeOptions { RetainedManagedBytes = OfficeRasterGuards.MaxDecodedBytes - 256 * 1024 };
        Assert.True(OfficeRasterImage.TryInspect(data, out _));
        Assert.False(OfficeRasterImage.TryInspect(data, out _, options));
        Assert.False(OfficeRasterImage.TryLoad(data, out _, options));
        Assert.False(OfficeRasterFrames.TryLoad(data, out _, options));
    }

    [Fact]
    public void PngAutomaticMetadataRespectsRemainingMemoryAfterDecoding() {
        byte[] png = EncodeUntaggedMetadataPng(new OfficeRasterImage(2, 2, OfficeColor.White));
        var metadata = new OfficeImageMetadata { XmpProfile = Encoding.ASCII.GetBytes(new string('x', 768 * 1024)) };
        byte[] data = OfficeImageMetadata.Apply(png, metadata);
        Assert.NotNull(OfficeRasterImage.Load(data).Metadata?.XmpProfile);
        var options = new OfficeRasterDecodeOptions { RetainedManagedBytes = OfficeRasterGuards.MaxDecodedBytes - 1024 * 1024 };
        Assert.Null(OfficeRasterImage.Load(data, options).Metadata?.XmpProfile);
        Assert.True(OfficeRasterImage.TryLoad(data, out var decoded, options));
        Assert.Null(decoded!.Metadata?.XmpProfile);
    }

    [Fact]
    public void AllFramesValidateOptionsEvenWhenInputIsEmpty() {
        var options = new OfficeRasterDecodeOptions { FrameIndex = 1 };
        Assert.Throws<ArgumentException>(() => OfficeRasterFrames.TryLoad(ReadOnlyMemory<byte>.Empty, out _, options));
        Assert.Throws<ArgumentException>(() => OfficeRasterFrames.Load(ReadOnlyMemory<byte>.Empty, options));
        Assert.Throws<OperationCanceledException>(() => OfficeRasterFrames.TryLoad(ReadOnlyMemory<byte>.Empty, out _, options, new CancellationToken(true)));
    }

    [Fact]
    public void PngContainerValidatesTextKeywordsAndCompressedTextStreams() {
        byte[] png = EncodeUntaggedMetadataPng(new OfficeRasterImage(1, 1, OfficeColor.White));
        byte[] compressed = OfficeZlibCodec.Compress(Encoding.UTF8.GetBytes("OfficeIMO"));
        byte[] zText = Encoding.ASCII.GetBytes("Comment")
            .Concat(new byte[] { 0, 0 })
            .Concat(compressed)
            .ToArray();
        byte[] internationalText = Encoding.ASCII.GetBytes("Description")
            .Concat(new byte[] { 0, 1, 0, 0, 0 })
            .Concat(compressed)
            .ToArray();
        byte[] invalidMethod = (byte[])zText.Clone();
        invalidMethod[8] = 1;
        byte[] invalidStream = (byte[])zText.Clone();
        invalidStream[invalidStream.Length - 1] ^= 0x01;
        byte[] invalidInternationalStream = (byte[])internationalText.Clone();
        invalidInternationalStream[invalidInternationalStream.Length - 1] ^= 0x01;
        byte[] unicodeInternationalText = Encoding.ASCII.GetBytes("Description")
            .Concat(new byte[] { 0, 0, 0, 0, 0 })
            .Concat(Encoding.UTF8.GetBytes("Zażółć 😀"))
            .ToArray();
        byte[] invalidUtf8InternationalText = Encoding.ASCII.GetBytes("Description")
            .Concat(new byte[] { 0, 0, 0, 0, 0, 0xC0, 0xAF })
            .ToArray();

        Assert.True(OfficeImageReader.TryValidateContent(
            InsertPngChunkBefore(png, "IDAT", "zTXt", zText), "compressed-text.png", out _));
        Assert.True(OfficeImageReader.TryValidateContent(
            InsertPngChunkBefore(png, "IDAT", "iTXt", internationalText), "international-text.png", out _));
        Assert.True(OfficeImageReader.TryValidateContent(
            InsertPngChunkBefore(png, "IDAT", "iTXt", unicodeInternationalText), "unicode-text.png", out _));
        Assert.False(OfficeImageReader.TryValidateContent(
            InsertPngChunkBefore(png, "IDAT", "zTXt", Array.Empty<byte>()), "empty-text.png", out _));
        Assert.False(OfficeImageReader.TryValidateContent(
            InsertPngChunkBefore(png, "IDAT", "zTXt", invalidMethod), "text-method.png", out _));
        Assert.False(OfficeImageReader.TryValidateContent(
            InsertPngChunkBefore(png, "IDAT", "zTXt", invalidStream), "text-stream.png", out _));
        Assert.False(OfficeImageReader.TryValidateContent(
            InsertPngChunkBefore(png, "IDAT", "iTXt", invalidInternationalStream), "international-stream.png", out _));
        Assert.False(OfficeImageReader.TryValidateContent(
            InsertPngChunkBefore(png, "IDAT", "iTXt", invalidUtf8InternationalText), "invalid-utf8.png", out _));
        Assert.False(OfficeImageReader.TryValidateContent(
            InsertPngChunkBefore(png, "IDAT", "tEXt", new byte[] { (byte)' ', 0 }), "text-keyword.png", out _));
    }

    [Fact]
    public void PngTextBudgetsRejectOversizedCompressedAndTranslatedTextWithoutThrowing() {
        byte[] png = EncodeUntaggedMetadataPng(new OfficeRasterImage(1, 1, OfficeColor.White));
        byte[] oversized = new byte[1024 * 1024 + 1];
        byte[] compressed = OfficeZlibCodec.Compress(oversized);
        byte[] zText = Encoding.ASCII.GetBytes("Comment")
            .Concat(new byte[] { 0, 0 })
            .Concat(compressed)
            .ToArray();
        byte[] internationalText = Encoding.ASCII.GetBytes("Description")
            .Concat(new byte[] { 0, 0, 0, 0 })
            .Concat(oversized)
            .Concat(new byte[] { 0 })
            .ToArray();

        Assert.False(OfficeImageReader.TryValidateContent(
            InsertPngChunkBefore(png, "IDAT", "zTXt", zText), "oversized-compressed-text.png", out _));
        Assert.False(OfficeImageReader.TryValidateContent(
            InsertPngChunkBefore(png, "IDAT", "iTXt", internationalText), "oversized-translated-text.png", out _));
    }

    [Fact]
    public void PngContainerRequiresOneValidModificationTime() {
        byte[] png = EncodeUntaggedMetadataPng(new OfficeRasterImage(1, 1, OfficeColor.White));
        byte[] leapSecond = { 0x07, 0xE8, 2, 29, 23, 59, 60 };
        byte[] beforeImageData = InsertPngChunkBefore(png, "IDAT", "tIME", leapSecond);
        byte[] afterImageData = InsertPngChunkBefore(png, "IEND", "tIME", leapSecond);
        byte[] duplicate = InsertPngChunkBefore(beforeImageData, "IEND", "tIME", leapSecond);
        byte[] invalidCalendarDate = { 0x07, 0xE7, 2, 29, 12, 0, 0 };
        byte[] invalidClock = { 0x07, 0xE8, 1, 1, 24, 0, 0 };

        Assert.True(OfficeImageReader.TryValidateContent(beforeImageData, "modified.png", out _));
        Assert.True(OfficeImageReader.TryValidateContent(afterImageData, "modified-after-data.png", out _));
        Assert.False(OfficeImageReader.TryValidateContent(duplicate, "duplicate-modified.png", out _));
        Assert.False(OfficeImageReader.TryValidateContent(
            InsertPngChunkBefore(png, "IDAT", "tIME", Array.Empty<byte>()), "empty-modified.png", out _));
        Assert.False(OfficeImageReader.TryValidateContent(
            InsertPngChunkBefore(png, "IDAT", "tIME", invalidCalendarDate), "invalid-date.png", out _));
        Assert.False(OfficeImageReader.TryValidateContent(
            InsertPngChunkBefore(png, "IDAT", "tIME", invalidClock), "invalid-clock.png", out _));
    }

    [Fact]
    public void CompleteContentValidationRejectsOutOfRangeOptionalTiffIfdValues() {
        byte[] tiff = OfficeTiffCodec.Encode(new OfficeRasterImage(1, 1, OfficeColor.White));
        int resolutionEntry = FindClassicTiffEntry(tiff, 282);
        WriteInt32LittleEndian(tiff, resolutionEntry + 8, tiff.Length + 8);

        Assert.True(OfficeImageReader.TryIdentifyByContent(tiff, "truncated-resolution.tiff", out _));
        Assert.False(OfficeImageReader.TryValidateContent(tiff, "truncated-resolution.tiff", out _));
        Assert.Throws<ArgumentException>(() =>
            new OfficeImageExportResult(OfficeImageExportFormat.Tiff, 1, 1, tiff));
    }

    private static int FindClassicTiffEntry(byte[] bytes, int expectedTag) {
        int ifdOffset = bytes[4] | bytes[5] << 8 | bytes[6] << 16 | bytes[7] << 24;
        int entryCount = bytes[ifdOffset] | bytes[ifdOffset + 1] << 8;
        for (int index = 0; index < entryCount; index++) {
            int entryOffset = ifdOffset + 2 + index * 12;
            int tag = bytes[entryOffset] | bytes[entryOffset + 1] << 8;
            if (tag == expectedTag) return entryOffset;
        }
        throw new InvalidOperationException("The expected TIFF entry was not found.");
    }

    private static byte[] CreateMinimalIccProfile() {
        var profile = new byte[132];
        WriteBigEndianInt32(profile, 0, profile.Length);
        Encoding.ASCII.GetBytes("acsp", 0, 4, profile, 36);
        return profile;
    }
}
