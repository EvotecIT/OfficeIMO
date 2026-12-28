using System.Globalization;
using System.Text;
using System.Collections.Concurrent;
using OfficeIMO.Core.Internal;
using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public partial class PdfOutputIntentRenderingTests {
    [Fact]
    public void RenderPage_AppliesOutputDeviceClassProfileToVectorColor() {
        byte[] profileBytes = IccMabTestProfiles.CreateRgbXyz16OutputDeviceWithDistinctOutputIntents();
        byte[] pdf = BuildPdf(profileBytes, "0.2 0.4 0.8 rg 10 10 20 20 re f");

        OfficeColor actual = Assert.Single(PdfPageImageRenderer.RenderPage(pdf).Shapes).Shape.FillColor!.Value;

        Assert.Equal(
            ExpectedOutputConversion(profileBytes, OfficeColor.FromRgb(51, 102, 204), OfficeIccRenderingIntent.RelativeColorimetric),
            actual);
    }

    [Fact]
    public void RenderPage_ConvertsMatchingDeviceCmykPaintDirectlyThroughOutputProfile() {
        byte[] profileBytes = IccMabTestProfiles.CreateCmykLab8Bidirectional();
        byte[] pdf = BuildPdf(profileBytes, "0.2 0.4 0.6 0.1 k 10 10 20 20 re f", profileEntries: "/N 4");
        Assert.True(OfficeIccColorProfile.TryCreate(profileBytes, out OfficeIccColorProfile? profile));
        Assert.NotNull(profile);
        Assert.True(profile!.TryConvert(
            new[] { 0.2D, 0.4D, 0.6D, 0.1D },
            OfficeIccRenderingIntent.RelativeColorimetric,
            out OfficeColor expected));

        OfficeColor actual = Assert.Single(PdfPageImageRenderer.RenderPage(pdf).Shapes).Shape.FillColor!.Value;

        Assert.Equal(expected, actual);
    }

    [Fact]
    public void OutputIntent_DoesNotTreatIccFallbackAsNativeDeviceCmyk() {
        byte[] profileBytes = IccMabTestProfiles.CreateCmykLab8Bidirectional();
        var profile = new PdfStream(new PdfDictionary(), profileBytes);
        var outputIntent = new PdfDictionary();
        outputIntent.Items["DestOutputProfile"] = new PdfReference(6, 0);
        var outputIntents = new PdfArray();
        outputIntents.Items.Add(outputIntent);
        var catalog = new PdfDictionary();
        catalog.Items["OutputIntents"] = outputIntents;
        var objects = new Dictionary<int, PdfIndirectObject> {
            [6] = new PdfIndirectObject(6, 0, profile)
        };
        PdfOutputIntentColorTransform transform = Assert.IsType<PdfOutputIntentColorTransform>(
            PdfOutputIntentColorTransform.TryCreate(catalog, objects, PdfReadLimits.DefaultMaxDecodedStreamBytes));
        PdfPageColorSpace colorSpace = PdfPageColorSpace.IccFallback(
            PdfPageColorSpaceKind.DeviceCmyk,
            new[] { 1D, 1D, 1D, 1D, 1D, 1D, 1D, 1D });
        double[] components = { 0D, 0D, 0D, 0D };
        Assert.True(colorSpace.TryConvertColor(
            components,
            OfficeIccRenderingIntent.RelativeColorimetric,
            out OfficeColor fallback));

        OfficeColor actual = transform.Apply(
            colorSpace,
            components,
            fallback,
            OfficeIccRenderingIntent.RelativeColorimetric);

        Assert.Equal(transform.Apply(fallback, OfficeIccRenderingIntent.RelativeColorimetric), actual);
    }

    [Fact]
    public void ImageIccProfile_IsConvertedBeforeDestinationOutputProfile() {
        byte[] sourceBytes = IccMabTestProfiles.CreateCmykLab8Bidirectional();
        byte[] destinationBytes = IccMabTestProfiles.CreateRgbXyz16WithDistinctOutputIntents();
        var sourceStream = new PdfStream(new PdfDictionary(), sourceBytes);
        sourceStream.Dictionary.Items["N"] = new PdfNumber(4);
        var sourceSpace = new PdfArray();
        sourceSpace.Items.Add(new PdfName("ICCBased"));
        sourceSpace.Items.Add(sourceStream);
        var destinationStream = new PdfStream(new PdfDictionary(), destinationBytes);
        var outputIntent = new PdfDictionary();
        outputIntent.Items["DestOutputProfile"] = new PdfReference(6, 0);
        var outputIntents = new PdfArray();
        outputIntents.Items.Add(outputIntent);
        var catalog = new PdfDictionary();
        catalog.Items["OutputIntents"] = outputIntents;
        var objects = new Dictionary<int, PdfIndirectObject> {
            [6] = new PdfIndirectObject(6, 0, destinationStream)
        };
        PdfOutputIntentColorTransform transform = Assert.IsType<PdfOutputIntentColorTransform>(
            PdfOutputIntentColorTransform.TryCreate(catalog, objects, PdfReadLimits.DefaultMaxDecodedStreamBytes));
        Assert.True(PdfImageColorSpaceNormalization.TryResolve(
            sourceSpace,
            string.Empty,
            objects,
            PdfReadLimits.DefaultMaxDecodedStreamBytes,
            OfficeIccRenderingIntent.RelativeColorimetric,
            transform,
            out PdfImageColorSpaceNormalization normalization));
        double[] components = { 0.1D, 0.2D, 0.3D, 0.4D };
        Assert.True(OfficeIccColorProfile.TryCreate(sourceBytes, out OfficeIccColorProfile? sourceProfile));
        Assert.NotNull(sourceProfile);
        Assert.True(sourceProfile!.TryConvert(components, OfficeIccRenderingIntent.RelativeColorimetric, out OfficeColor sourceColor));

        Assert.True(normalization.TryConvertComponents(components, out OfficeColor actual));

        Assert.Equal(transform.Apply(sourceColor, OfficeIccRenderingIntent.RelativeColorimetric), actual);
    }

    [Fact]
    public void OutputIntent_ConvertsNativeDeviceRgbComponentsDirectly() {
        byte[] profileBytes = IccMabTestProfiles.CreateRgbXyz16WithDistinctOutputIntents();
        var profile = new PdfStream(new PdfDictionary(), profileBytes);
        var outputIntent = new PdfDictionary();
        outputIntent.Items["DestOutputProfile"] = new PdfReference(6, 0);
        var outputIntents = new PdfArray();
        outputIntents.Items.Add(outputIntent);
        var catalog = new PdfDictionary();
        catalog.Items["OutputIntents"] = outputIntents;
        var objects = new Dictionary<int, PdfIndirectObject> {
            [6] = new PdfIndirectObject(6, 0, profile)
        };
        PdfOutputIntentColorTransform transform = Assert.IsType<PdfOutputIntentColorTransform>(
            PdfOutputIntentColorTransform.TryCreate(catalog, objects, PdfReadLimits.DefaultMaxDecodedStreamBytes));
        double[] components = { 0.2D, 0.4D, 0.6D };
        PdfPageColorSpace colorSpace = PdfPageColorSpaceKind.DeviceRgb;
        Assert.True(colorSpace.TryConvertColor(
            components,
            OfficeIccRenderingIntent.RelativeColorimetric,
            out OfficeColor fallback));
        Assert.True(OfficeIccColorProfile.TryCreate(profileBytes, out OfficeIccColorProfile? parsedProfile));
        Assert.True(parsedProfile!.TryConvert(
            components,
            OfficeIccRenderingIntent.RelativeColorimetric,
            out OfficeColor expected));

        OfficeColor actual = transform.Apply(
            colorSpace,
            components,
            fallback,
            OfficeIccRenderingIntent.RelativeColorimetric);

        Assert.Equal(expected, actual);
    }

    [Fact]
    public void IccProfile_AcceptsMbaClutWithoutOptionalACurves() {
        byte[] profileBytes = IccMabTestProfiles.CreateRgbXyz16BidirectionalWithoutOutputCurves();

        Assert.True(OfficeIccColorProfile.TryCreate(profileBytes, out OfficeIccColorProfile? profile));
        Assert.NotNull(profile);
        Assert.True(profile!.TrySoftProof(OfficeColor.FromRgb(64, 128, 192), out _));
    }

    [Fact]
    public void DrawingEffect_ExplicitRelativeIntentOverridesInheritedPerceptualIntent() {
        PdfPageDrawingEffect inherited = PdfPageDrawingEffect.Default
            .WithRenderingIntent(OfficeIccRenderingIntent.Perceptual);
        PdfPageDrawingEffect local = PdfPageDrawingEffect.Default
            .WithRenderingIntent(OfficeIccRenderingIntent.RelativeColorimetric);

        PdfPageDrawingEffect actual = local.OverlayOn(inherited);

        Assert.Equal(OfficeIccRenderingIntent.RelativeColorimetric, actual.RenderingIntent);
        Assert.True(actual.HasRenderingIntent);
    }

    [Theory]
    [InlineData("Perceptual")]
    [InlineData("RelativeColorimetric")]
    public void RenderPage_AppliesDestinationProfileToDirectVectorColorAfterLateRenderingIntent(string intentName) {
        byte[] profileBytes = IccMabTestProfiles.CreateRgbXyz16WithDistinctOutputIntents();
        byte[] pdf = BuildPdf(
            profileBytes,
            "0.2 0.4 0.8 rg /" + intentName + " ri 10 10 20 20 re f",
            profileEntries: string.Empty);

        OfficeColor actual = Assert.Single(PdfPageImageRenderer.RenderPage(pdf).Shapes).Shape.FillColor!.Value;

        Assert.Equal(ExpectedOutputConversion(profileBytes, OfficeColor.FromRgb(51, 102, 204), ParseIntent(intentName)), actual);
    }

    [Fact]
    public void RenderPage_AppliesDestinationProfileToImplicitDefaultBlack() {
        byte[] profileBytes = IccMabTestProfiles.CreateRgbXyz16WithDistinctOutputIntents();
        byte[] pdf = BuildPdf(
            profileBytes,
            "/RelativeColorimetric ri 10 10 20 20 re f");

        OfficeColor actual = Assert.Single(PdfPageImageRenderer.RenderPage(pdf).Shapes).Shape.FillColor!.Value;

        Assert.Equal(
            ExpectedSoftProof(profileBytes, OfficeColor.Black, OfficeIccRenderingIntent.RelativeColorimetric),
            actual);
    }

    [Fact]
    public void RenderPage_AppliesDestinationProfileToTextAndInheritedFormPaint() {
        byte[] profileBytes = IccMabTestProfiles.CreateRgbXyz16WithDistinctOutputIntents();
        const string formContent = "0 0 10 10 re f";
        string resources =
            "/Font << /F1 << /Type /Font /Subtype /Type1 /BaseFont /Helvetica >> >> " +
            "/XObject << /Fm 5 0 R >>";
        string extraObjects =
            "5 0 obj\n<< /Type /XObject /Subtype /Form /BBox [0 0 10 10] /Length " +
            Encoding.ASCII.GetByteCount(formContent).ToString(CultureInfo.InvariantCulture) +
            " >>\nstream\n" + formContent + "\nendstream\nendobj\n";
        const string content =
            "0.2 0.4 0.8 rg /Perceptual ri q 1 0 0 1 10 10 cm /Fm Do Q " +
            "BT /F1 12 Tf 10 40 Td (A) Tj ET";
        byte[] pdf = BuildPdf(profileBytes, content, resources, extraObjects);
        OfficeColor expected = ExpectedOutputConversion(
            profileBytes,
            OfficeColor.FromRgb(51, 102, 204),
            OfficeIccRenderingIntent.Perceptual);

        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);

        Assert.Equal(expected, Assert.Single(drawing.Shapes).Shape.FillColor);
        Assert.Equal(expected, Assert.Single(drawing.Elements.OfType<OfficeDrawingText>()).Color);
    }

    [Fact]
    public void TextEditing_RejectsRestampingOutputManagedText() {
        byte[] profileBytes = IccMabTestProfiles.CreateRgbXyz16WithDistinctOutputIntents();
        string resources = "/Font << /F1 << /Type /Font /Subtype /Type1 /BaseFont /Helvetica >> >>";
        byte[] pdf = BuildPdf(
            profileBytes,
            "0.2 0.4 0.8 rg BT /F1 12 Tf 10 40 Td (managed) Tj ET",
            resources);
        PdfTextMatch match = Assert.Single(PdfDocument.Load(pdf).TextEditor.Find(
            "managed",
            new PdfTextSearchOptions { MatchCase = true }));
        var region = new PdfPageRegion(1, match.X, match.Y, match.Width, match.Height);

        Assert.Throws<NotSupportedException>(() =>
            PdfDocument.Load(pdf).TextEditor.Move(region, 5D, 0D));
    }

    [Fact]
    public void RenderPage_DetectsTransparencyInInvokedType3GlyphBeforeSoftProofing() {
        byte[] profileBytes = IccMabTestProfiles.CreateRgbXyz16WithDistinctOutputIntents();
        const string glyphContent = "500 0 d0 /Transparent gs 0.2 0.4 0.8 rg 0 0 500 700 re f";
        string resources = "/Font << /F3 5 0 R >>";
        string extraObjects =
            "5 0 obj\n<< /Type /Font /Subtype /Type3 /PaintType 1 /FontBBox [0 0 500 700] " +
            "/FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 7 0 R >> " +
            "/Encoding << /Differences [65 /A] >> /FirstChar 65 /LastChar 65 /Widths [500] " +
            "/Resources << /ExtGState << /Transparent << /ca 0.5 >> >> >> >>\nendobj\n" +
            "7 0 obj\n<< /Length " + Encoding.ASCII.GetByteCount(glyphContent).ToString(CultureInfo.InvariantCulture) +
            " >>\nstream\n" + glyphContent + "\nendstream\nendobj\n";
        byte[] pdf = BuildPdf(
            profileBytes,
            "BT /F3 40 Tf 10 10 Td (A) Tj ET",
            resources,
            extraObjects);
        PdfReadPage page = PdfReadDocument.Open(pdf).Pages[0];

        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);

        Assert.Equal(OfficeColor.FromRgb(51, 102, 204), FindSingleShapeColor(drawing));
        Assert.Contains(
            page.GetRenderCapabilityDiagnostics(),
            diagnostic => diagnostic.Code == PdfRenderCapabilities.OutputIntentTransparencyId);
    }

    [Fact]
    public void ExtractText_DoesNotDrawType3GlyphsToApplyTheOutputIntent() {
        byte[] profileBytes = IccMabTestProfiles.CreateRgbXyz16WithDistinctOutputIntents();
        const string glyphContent = "500 0 d0 0.2 0.4 0.8 rg 0 0 500 700 re f";
        string extraObjects =
            "5 0 obj\n<< /Type /Font /Subtype /Type3 /PaintType 1 /FontBBox [0 0 500 700] " +
            "/FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 7 0 R >> " +
            "/Encoding << /Differences [65 /A] >> /FirstChar 65 /LastChar 65 /Widths [500] /Resources << >> >>\nendobj\n" +
            "7 0 obj\n<< /Length " + Encoding.ASCII.GetByteCount(glyphContent).ToString(CultureInfo.InvariantCulture) +
            " >>\nstream\n" + glyphContent + "\nendstream\nendobj\n";
        var options = new PdfLoadOptions { Limits = new PdfReadLimits { MaxType3GlyphInvocationsPerPage = 2 } };

        // Three glyphs exceed the drawing limit, which text extraction never reaches because it returns no colors.
        PdfReadPage page = PdfReadDocument.Open(
            BuildPdf(profileBytes, "BT /F3 40 Tf 10 10 Td (AAA) Tj ET", "/Font << /F3 5 0 R >>", extraObjects), options).Pages[0];

        Assert.Equal("AAA", page.ExtractText().Trim());
        Assert.Equal(nameof(PdfReadLimits.MaxType3GlyphInvocationsPerPage),
            Assert.Throws<OfficeLimitExceededException>(() => page.ToDrawing()).LimitName);
    }

    [Fact]
    public void ExtractImages_AppliesDestinationProfileToDeviceRgbAndIndexedSamples() {
        byte[] profileBytes = IccMabTestProfiles.CreateRgbXyz16WithDistinctOutputIntents();
        OfficeColor expected = ExpectedOutputConversion(
            profileBytes,
            OfficeColor.FromRgb(51, 102, 204),
            OfficeIccRenderingIntent.Perceptual);
        OfficeColor other = ExpectedOutputConversion(
            profileBytes,
            OfficeColor.FromRgb(204, 51, 102),
            OfficeIccRenderingIntent.Perceptual);
        byte[] directPdf = BuildImagePdf(
            profileBytes,
            "/DeviceRGB",
            new byte[] { 51, 102, 204, 51, 102, 204, 204, 51, 102, 51, 102, 204 },
            "/Intent /Perceptual", width: 4);
        byte[] indexedPdf = BuildImagePdf(
            profileBytes,
            "[/Indexed /DeviceRGB 1 <0000003366CC>]",
            new byte[] { 1 },
            "/Intent /Perceptual");

        PdfExtractedImage directImage = Assert.Single(PdfImageExtractor.ExtractImages(directPdf));
        Assert.True(OfficePngReader.TryDecode(directImage.Bytes, out OfficeRasterImage? raster));
        Assert.Equal(new[] { expected, expected, other, expected },
            Enumerable.Range(0, 4).Select(x => raster!.GetPixel(x, 0)));
        Assert.Equal(expected, ReadSingleExtractedPixel(indexedPdf));
    }

    [Fact]
    public void ExtractImages_NormalizesDctPayloadWhenDestinationProfileRequiresSoftProofing() {
        byte[] profileBytes = IccMabTestProfiles.CreateRgbXyz16WithDistinctOutputIntents();
        byte[] jpeg = OfficeJpegCodec.Encode(
            OfficeRasterImage.FromRgba32(1, 1, new byte[] { 51, 102, 204, 255 }),
            new OfficeJpegEncodeOptions { Quality = 100, Subsampling = OfficeJpegSubsampling.Y444 });
        Assert.True(OfficeJpegCodec.TryDecode(jpeg, out OfficeRasterImage? decoded));
        OfficeColor expected = ExpectedOutputConversion(
            profileBytes,
            decoded!.GetPixel(0, 0),
            OfficeIccRenderingIntent.RelativeColorimetric);
        byte[] pdf = BuildImagePdf(
            profileBytes,
            "/DeviceRGB",
            jpeg,
            "/Filter /DCTDecode /Intent /RelativeColorimetric");

        Assert.Equal(expected, ReadSingleExtractedPixel(pdf));
    }

    [Fact]
    public void RenderPage_ConvertsDestinationProfileShadingAndPatternTiles() {
        byte[] profileBytes = IccMabTestProfiles.CreateRgbXyz16WithDistinctOutputIntents();
        OfficeColor expectedBlue = ExpectedOutputConversion(
            profileBytes,
            OfficeColor.FromRgb(51, 102, 204),
            OfficeIccRenderingIntent.RelativeColorimetric);
        const string tileContent = "0.2 0.4 0.8 rg 0 0 10 10 re f";
        string resources = "/Shading << /Sh 5 0 R >> /Pattern << /P 8 0 R >>";
        string extraObjects =
            "5 0 obj\n<< /ShadingType 2 /ColorSpace /DeviceRGB /Coords [0 0 100 0] /Function 7 0 R >>\nendobj\n" +
            "7 0 obj\n<< /FunctionType 2 /Domain [0 1] /C0 [0.2 0.4 0.8] /C1 [1 0 0] /N 1 >>\nendobj\n" +
            "8 0 obj\n<< /Type /Pattern /PatternType 1 /PaintType 1 /TilingType 1 /BBox [0 0 10 10] /XStep 10 /YStep 10 /Resources << >> /Length " +
            Encoding.ASCII.GetByteCount(tileContent).ToString(CultureInfo.InvariantCulture) +
            " >>\nstream\n" + tileContent + "\nendstream\nendobj\n";
        byte[] pdf = BuildPdf(
            profileBytes,
            "/RelativeColorimetric ri /Sh sh /Pattern cs /P scn 0 20 20 20 re f",
            resources,
            extraObjects);
        PdfReadPage page = PdfReadDocument.Open(pdf).Pages[0];

        OfficeDrawing drawing = page.ToDrawing();
        OfficeDrawing tile = Assert.Single(drawing.Elements.OfType<OfficeDrawingGroup>()
            .SelectMany(group => group.Drawing.Elements).OfType<OfficeDrawingTilingPattern>()).Tile;

        Assert.DoesNotContain(drawing.Shapes, shape => shape.Shape.FillGradient != null);
        Assert.Equal(expectedBlue, Assert.Single(tile.Shapes).Shape.FillColor);
        // The shading is calculated for each pixel, so it starts at the converted colour as well.
        OfficeColor start = OfficeDrawingRasterRenderer.Render(drawing).GetPixel(0, 10);
        Assert.InRange(Math.Abs(start.R - expectedBlue.R), 0, 4);
        Assert.InRange(Math.Abs(start.B - expectedBlue.B), 0, 4);
        Assert.DoesNotContain(page.GetRenderCapabilityDiagnostics(),
            diagnostic => diagnostic.Code == PdfRenderCapabilities.UnsupportedShadingId);
    }

    [Fact]
    public void ExportImage_ReportsUnsupportedDestinationProfileAndPreservesAuthoredColor() {
        byte[] inputOnlyProfile = IccMabTestProfiles.CreateRgbXyzBOnly();
        byte[] pdf = BuildPdf(inputOnlyProfile, "0.2 0.4 0.8 rg 10 10 20 20 re f");
        PdfReadPage page = PdfReadDocument.Open(pdf).Pages[0];

        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);
        OfficeImageExportResult export = page.ToImage();

        Assert.Equal(OfficeColor.FromRgb(51, 102, 204), Assert.Single(drawing.Shapes).Shape.FillColor);
        Assert.Contains(export.Diagnostics, diagnostic =>
            diagnostic.Code == PdfRenderCapabilities.UnsupportedIccOutputIntentId);
    }

    [Fact]
    public void Open_DoesNotDecodeOversizedDestinationProfileUntilRenderingNeedsIt() {
        byte[] profileBytes = IccMabTestProfiles.CreateRgbXyz16BidirectionalWithTransformedOutput();
        byte[] compressedProfile = OfficeZlibCodec.Compress(profileBytes);
        byte[] pdf = BuildPdf(
            compressedProfile,
            "0.2 0.4 0.8 rg 10 10 20 20 re f",
            profileEntries: "/Filter /FlateDecode");
        var options = new PdfLoadOptions {
            Limits = new PdfReadLimits { MaxDecodedStreamBytes = profileBytes.Length - 1 }
        };

        PdfReadDocument document = PdfReadDocument.Open(pdf, options);

        PdfOutputIntentInfo intent = Assert.Single(document.OutputIntents);
        Assert.True(intent.HasDestinationOutputProfile);
        Assert.Equal(6, intent.DestinationOutputProfileObjectNumber);
        Assert.Throws<OfficeLimitExceededException>(() => _ = intent.DestinationOutputProfileSizeBytes);
        Assert.Throws<OfficeLimitExceededException>(() => PdfPageImageRenderer.RenderPage(document));
    }

    [Fact]
    public void IccProfileCache_SharesDecodedBytesAcrossConcurrentMetadataAndProfileReads() {
        byte[] profileBytes = PdfIccProfiles.SrgbIec6196621;
        var dictionary = new PdfDictionary();
        dictionary.Items["Filter"] = new PdfName("FlateDecode");
        var stream = new PdfStream(dictionary, OfficeZlibCodec.Compress(profileBytes));
        var objects = new Dictionary<int, PdfIndirectObject>();
        var decoded = new ConcurrentBag<byte[]>();

        Parallel.For(0, 32, index => {
            if ((index & 1) == 0) {
                Assert.True(PdfIccProfileCache.TryReadBytes(stream, objects, profileBytes.Length, out byte[] bytes));
                decoded.Add(bytes);
            } else {
                Assert.True(PdfIccProfileCache.TryRead(stream, objects, profileBytes.Length, out OfficeIccColorProfile? profile));
                Assert.NotNull(profile);
            }
        });

        byte[] first = Assert.Single(decoded.Take(1));
        Assert.All(decoded, bytes => Assert.Same(first, bytes));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void OutputIntentMetadataRemainsReadableAfterReleasingBorrowedInput(bool useStream) {
        byte[] profileBytes = PdfIccProfiles.SrgbIec6196621;
        byte[] pdf = BuildPdfWithTwoOutputProfiles(profileBytes, indirectProfileParameters: true);
        PdfOutputIntentInfo fromInspection;
        using var input = new MemoryStream(pdf, writable: false);
        using (PdfDocument document = useStream ? PdfDocument.Load(input, new PdfLoadOptions { InputMode = PdfInputMode.Seekable }) : PdfDocument.Load((ReadOnlyMemory<byte>)pdf)) {
            fromInspection = document.Inspect().OutputIntents[1];
            Assert.True(fromInspection.HasDestinationOutputProfile);
        }

        input.Dispose();
        Array.Clear(pdf, 0, pdf.Length);

        Assert.Equal(profileBytes.Length, fromInspection.DestinationOutputProfileSizeBytes);
        Assert.Equal(profileBytes.Length, fromInspection.DestinationOutputProfileDeclaredSizeBytes);
        Assert.True(fromInspection.DestinationOutputProfileHasIccSignature);
    }
    [Fact]
    public void OutputIntentMetadata_BoundsDistinctRetainedProfileBytesAcrossDocument() {
        byte[] profileBytes = PdfIccProfiles.SrgbIec6196621;
        byte[] pdf = BuildPdfWithTwoOutputProfiles(profileBytes);
        PdfReadDocument document = PdfReadDocument.Open(pdf, new PdfLoadOptions {
            Limits = new PdfReadLimits { MaxDecodedStreamBytes = profileBytes.Length + 16 }
        });

        Assert.Equal(2, document.OutputIntents.Count);
        Assert.Equal(profileBytes.Length, document.OutputIntents[0].DestinationOutputProfileSizeBytes);
        OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() =>
            _ = document.OutputIntents[1].DestinationOutputProfileSizeBytes);

        Assert.Equal(nameof(PdfReadLimits.MaxDecodedStreamBytes), exception.LimitName);
        Assert.Equal(profileBytes.Length + 16, exception.Limit);
        Assert.Equal(profileBytes.Length * 2L, exception.Actual);
    }

    [Fact]
    public void IndexedImageNormalization_UsesAuthoredDeviceComponentsForMatchingOutputProfile() {
        byte[] profileBytes = IccMabTestProfiles.CreateRgbXyz16WithDistinctOutputIntents();
        var profileStream = new PdfStream(new PdfDictionary(), profileBytes);
        var outputIntent = new PdfDictionary();
        outputIntent.Items["DestOutputProfile"] = profileStream;
        var outputIntents = new PdfArray();
        outputIntents.Items.Add(outputIntent);
        var catalog = new PdfDictionary();
        catalog.Items["OutputIntents"] = outputIntents;
        PdfOutputIntentColorTransform transform = Assert.IsType<PdfOutputIntentColorTransform>(
            PdfOutputIntentColorTransform.TryCreate(
                catalog,
                new Dictionary<int, PdfIndirectObject>(),
                profileBytes.Length));
        var indexed = new PdfArray();
        indexed.Items.Add(new PdfName("Indexed"));
        indexed.Items.Add(new PdfName("DeviceRGB"));
        indexed.Items.Add(new PdfNumber(1));
        indexed.Items.Add(new PdfStringObj(new byte[] { 0, 0, 0, 51, 102, 204 }));

        Assert.True(PdfImageColorSpaceNormalization.TryResolve(
            indexed,
            string.Empty,
            new Dictionary<int, PdfIndirectObject>(),
            profileBytes.Length,
            OfficeIccRenderingIntent.Perceptual,
            transform,
            out PdfImageColorSpaceNormalization normalization));
        Assert.True(normalization.TryConvertComponents(new[] { 1D }, out OfficeColor actual));

        Assert.Equal(
            ExpectedOutputConversion(
                profileBytes,
                OfficeColor.FromRgb(51, 102, 204),
                OfficeIccRenderingIntent.Perceptual),
            actual);
    }

    [Fact]
    public void OutputIntent_ConvertsTintedNativeAlternateComponentsDirectly() {
        byte[] profileBytes = IccMabTestProfiles.CreateRgbXyz16WithDistinctOutputIntents();
        PdfOutputIntentColorTransform transform = CreateOutputIntentTransform(profileBytes);
        PdfPageColorSpace separation = PdfPageColorSpace.Alternate(
            PdfPageColorSpaceKind.Separation,
            1,
            PdfPageColorSpaceKind.DeviceRgb,
            static (_, output) => {
                output[0] = 0.2D;
                output[1] = 0.4D;
                output[2] = 0.8D;
                return true;
            },
            evaluationCost: 1,
            evaluationBudget: static _ => true);
        Assert.True(OfficeIccColorProfile.TryCreate(profileBytes, out OfficeIccColorProfile? profile));
        Assert.True(profile!.TryConvert(
            new[] { 0.2D, 0.4D, 0.8D },
            OfficeIccRenderingIntent.Perceptual,
            out OfficeColor expected));

        Assert.True(transform.TryApplyDirect(
            separation,
            new[] { 0.5D },
            OfficeIccRenderingIntent.Perceptual,
            out OfficeColor actual));

        Assert.Equal(expected, actual);
    }

    [Fact]
    public void OutputIntent_DirectEligibilityDoesNotEvaluateTintTransform() {
        int evaluations = 0;
        PdfPageColorSpace separation = PdfPageColorSpace.Alternate(
            PdfPageColorSpaceKind.Separation,
            1,
            PdfPageColorSpaceKind.DeviceGray,
            (_, output) => {
                evaluations++;
                output[0] = 0.5D;
                return true;
            },
            evaluationCost: 1,
            evaluationBudget: static _ => true);

        bool eligible = separation.CanMapDirectlyToOutputProfile(profileComponentCount: 3);

        Assert.False(eligible);
        Assert.Equal(0, evaluations);
    }

    [Fact]
    public void SeparationImageNormalization_UsesTintedNativeAlternateComponentsForMatchingOutputProfile() {
        byte[] profileBytes = IccMabTestProfiles.CreateRgbXyz16WithDistinctOutputIntents();
        PdfOutputIntentColorTransform transform = CreateOutputIntentTransform(profileBytes);
        var function = new PdfDictionary();
        function.Items["FunctionType"] = new PdfNumber(2);
        function.Items["Domain"] = NumberArray(0D, 1D);
        function.Items["C0"] = NumberArray(0.2D, 0.4D, 0.8D);
        function.Items["C1"] = NumberArray(0.2D, 0.4D, 0.8D);
        function.Items["N"] = new PdfNumber(1D);
        var colorSpace = new PdfArray();
        colorSpace.Items.Add(new PdfName("Separation"));
        colorSpace.Items.Add(new PdfName("Spot"));
        colorSpace.Items.Add(new PdfName("DeviceRGB"));
        colorSpace.Items.Add(function);
        Assert.True(PdfImageColorSpaceNormalization.TryResolve(
            colorSpace,
            string.Empty,
            new Dictionary<int, PdfIndirectObject>(),
            profileBytes.Length,
            OfficeIccRenderingIntent.Perceptual,
            transform,
            out PdfImageColorSpaceNormalization normalization));
        Assert.True(OfficeIccColorProfile.TryCreate(profileBytes, out OfficeIccColorProfile? profile));
        Assert.True(profile!.TryConvert(
            new[] { 0.2D, 0.4D, 0.8D },
            OfficeIccRenderingIntent.Perceptual,
            out OfficeColor expected));

        Assert.True(normalization.TryConvertComponents(new[] { 0.5D }, out OfficeColor actual));

        Assert.Equal(expected, actual);
    }

    [Fact]
    public void RenderPage_PublishesDestinationProfileSafelyAcrossConcurrentFirstUse() {
        byte[] profileBytes = IccMabTestProfiles.CreateRgbXyz16WithDistinctOutputIntents();
        byte[] pdf = BuildPdf(profileBytes, "0.2 0.4 0.8 rg 10 10 20 20 re f");
        PdfReadDocument document = PdfReadDocument.Open(pdf);
        OfficeColor expected = ExpectedOutputConversion(
            profileBytes,
            OfficeColor.FromRgb(51, 102, 204),
            OfficeIccRenderingIntent.RelativeColorimetric);
        var colors = new ConcurrentBag<OfficeColor>();

        Parallel.For(0, 32, _ =>
            colors.Add(Assert.Single(PdfPageImageRenderer.RenderPage(document).Shapes).Shape.FillColor!.Value));

        Assert.Equal(32, colors.Count);
        Assert.All(colors, color => Assert.Equal(expected, color));
    }

    [Fact]
    public void RenderPage_TreatsNullAndEmptyOutputIntentDeclarationsAsAbsent() {
        byte[] profileBytes = IccMabTestProfiles.CreateRgbXyz16WithDistinctOutputIntents();
        byte[] nullPdf = BuildPdf(
            profileBytes,
            "0.2 0.4 0.8 rg 10 10 20 20 re f",
            outputIntents: "null");
        byte[] emptyPdf = BuildPdf(
            profileBytes,
            "0.2 0.4 0.8 rg 10 10 20 20 re f",
            outputIntents: "[]");

        Assert.Equal(OfficeColor.FromRgb(51, 102, 204), Assert.Single(PdfPageImageRenderer.RenderPage(nullPdf).Shapes).Shape.FillColor);
        Assert.Equal(OfficeColor.FromRgb(51, 102, 204), Assert.Single(PdfPageImageRenderer.RenderPage(emptyPdf).Shapes).Shape.FillColor);
        Assert.DoesNotContain(PdfReadDocument.Open(nullPdf).Pages[0].GetRenderCapabilityDiagnostics(),
            diagnostic => diagnostic.Code.Contains("output-intent", StringComparison.Ordinal));

        byte[] indirectNullPdf = BuildPdf(
            profileBytes,
            "0.2 0.4 0.8 rg 10 10 20 20 re f",
            extraObjects: "7 0 obj\nnull\nendobj\n",
            outputIntents: "7 0 R");
        Assert.Equal(OfficeColor.FromRgb(51, 102, 204), Assert.Single(PdfPageImageRenderer.RenderPage(indirectNullPdf).Shapes).Shape.FillColor);
    }

    [Theory]
    [InlineData("null", "")]
    [InlineData("7 0 R", "7 0 obj\nnull\nendobj\n")]
    public void RenderPage_DefaultsOptionalNullProfileComponentCount(string nValue, string extraObjects) {
        byte[] profileBytes = IccMabTestProfiles.CreateRgbXyz16WithDistinctOutputIntents();
        byte[] pdf = BuildPdf(
            profileBytes,
            "0.2 0.4 0.8 rg 10 10 20 20 re f",
            extraObjects: extraObjects,
            profileEntries: "/N " + nValue);

        OfficeColor actual = Assert.Single(PdfPageImageRenderer.RenderPage(pdf).Shapes).Shape.FillColor!.Value;

        Assert.Equal(ExpectedOutputConversion(
            profileBytes,
            OfficeColor.FromRgb(51, 102, 204),
            OfficeIccRenderingIntent.RelativeColorimetric), actual);
    }

    [Fact]
    public void RenderPage_SkipsNullProfileAndUsesLaterValidOutputIntent() {
        byte[] profileBytes = IccMabTestProfiles.CreateRgbXyz16WithDistinctOutputIntents();
        byte[] pdf = BuildPdf(
            profileBytes,
            "0.2 0.4 0.8 rg 10 10 20 20 re f",
            outputIntents: "[<< /Type /OutputIntent /DestOutputProfile null >> << /Type /OutputIntent /DestOutputProfile 6 0 R >>]");

        OfficeColor actual = Assert.Single(PdfPageImageRenderer.RenderPage(pdf).Shapes).Shape.FillColor!.Value;

        Assert.Equal(ExpectedOutputConversion(
            profileBytes,
            OfficeColor.FromRgb(51, 102, 204),
            OfficeIccRenderingIntent.RelativeColorimetric), actual);

        byte[] indirectNullPdf = BuildPdf(
            profileBytes,
            "0.2 0.4 0.8 rg 10 10 20 20 re f",
            extraObjects: "7 0 obj\nnull\nendobj\n",
            outputIntents: "[<< /Type /OutputIntent /DestOutputProfile 7 0 R >> << /Type /OutputIntent /DestOutputProfile 6 0 R >>]");
        Assert.Equal(
            actual,
            Assert.Single(PdfPageImageRenderer.RenderPage(indirectNullPdf).Shapes).Shape.FillColor);
    }

    [Fact]
    public void RenderPage_TreatsNullOnlyProfileCandidatesAsAbsent() {
        byte[] profileBytes = IccMabTestProfiles.CreateRgbXyz16WithDistinctOutputIntents();
        byte[] pdf = BuildPdf(
            profileBytes,
            "0.2 0.4 0.8 rg 10 10 20 20 re f",
            outputIntents: "[<< /Type /OutputIntent /DestOutputProfile null >>]");
        PdfReadPage page = PdfReadDocument.Open(pdf).Pages[0];

        Assert.Equal(OfficeColor.FromRgb(51, 102, 204), Assert.Single(PdfPageImageRenderer.RenderPage(pdf).Shapes).Shape.FillColor);
        Assert.DoesNotContain(page.GetRenderCapabilityDiagnostics(),
            diagnostic => diagnostic.Code.Contains("output-intent", StringComparison.Ordinal));
    }

    [Fact]
    public void RenderPage_FailsClosedForCyclicProfileComponentCount() {
        byte[] profileBytes = IccMabTestProfiles.CreateRgbXyz16WithDistinctOutputIntents();
        byte[] pdf = BuildPdf(
            profileBytes,
            "0.2 0.4 0.8 rg 10 10 20 20 re f",
            extraObjects: "7 0 obj\n8 0 R\nendobj\n8 0 obj\n7 0 R\nendobj\n",
            profileEntries: "/N 7 0 R");
        PdfReadPage page = PdfReadDocument.Open(pdf).Pages[0];

        Assert.Equal(OfficeColor.FromRgb(51, 102, 204), Assert.Single(PdfPageImageRenderer.RenderPage(pdf).Shapes).Shape.FillColor);
        Assert.Contains(page.GetRenderCapabilityDiagnostics(),
            diagnostic => diagnostic.Code == PdfRenderCapabilities.UnsupportedIccOutputIntentId);
    }

    [Fact]
    public void RenderPage_UnmatchedRestorePreservesProofedDefaultAndInheritedFormPaint() {
        byte[] profileBytes = IccMabTestProfiles.CreateRgbXyz16WithDistinctOutputIntents();
        const string formContent = "Q 0 0 10 10 re f";
        string resources = "/XObject << /Fm 5 0 R >>";
        string extraObjects =
            "5 0 obj\n<< /Type /XObject /Subtype /Form /BBox [0 0 10 10] /Length " +
            Encoding.ASCII.GetByteCount(formContent).ToString(CultureInfo.InvariantCulture) +
            " >>\nstream\n" + formContent + "\nendstream\nendobj\n";
        byte[] pdf = BuildPdf(
            profileBytes,
            "Q 0 0 10 10 re f 0.2 0.4 0.8 rg q 1 0 0 1 20 0 cm /Fm Do Q",
            resources,
            extraObjects);
        OfficeColor expectedBlack = ExpectedSoftProof(
            profileBytes,
            OfficeColor.Black,
            OfficeIccRenderingIntent.RelativeColorimetric);
        OfficeColor expectedBlue = ExpectedOutputConversion(
            profileBytes,
            OfficeColor.FromRgb(51, 102, 204),
            OfficeIccRenderingIntent.RelativeColorimetric);

        OfficeColor[] colors = PdfPageImageRenderer.RenderPage(pdf).Shapes.Select(shape => shape.Shape.FillColor!.Value).ToArray();

        Assert.Contains(expectedBlack, colors);
        Assert.Contains(expectedBlue, colors);
    }

    [Fact]
    public void RenderPage_DiagnosesTransparencyAndPreservesAuthoredColorsBeforeComposition() {
        byte[] profileBytes = IccMabTestProfiles.CreateRgbXyz16WithDistinctOutputIntents();
        byte[] pdf = BuildPdf(
            profileBytes,
            "0.2 0.4 0.8 rg /GS gs 10 10 20 20 re f",
            resources: "/ExtGState << /GS << /Type /ExtGState /BM [/Multiply /Normal] >> >>");
        PdfReadPage page = PdfReadDocument.Open(pdf).Pages[0];

        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);

        Assert.Equal(OfficeColor.FromRgb(51, 102, 204), FindSingleShapeColor(drawing));
        Assert.Contains(page.GetRenderCapabilityDiagnostics(),
            diagnostic => diagnostic.Code == PdfRenderCapabilities.OutputIntentTransparencyId);
    }

    [Fact]
    public void RenderPage_DiagnosesSynthesizedHighlightTransparencyBeforeSoftProofing() {
        byte[] profileBytes = IccMabTestProfiles.CreateRgbXyz16WithDistinctOutputIntents();
        byte[] pdf = BuildPdf(
            profileBytes,
            "0.2 0.4 0.8 rg 10 10 20 20 re f",
            extraObjects: "7 0 obj\n<< /Type /Annot /Subtype /Highlight /Rect [10 10 30 30] /C [1 1 0] >>\nendobj\n",
            pageEntries: "/Annots [7 0 R]");
        PdfReadPage page = PdfReadDocument.Open(pdf).Pages[0];

        OfficeDrawing drawing = page.ToDrawing();

        Assert.Contains(drawing.Shapes, shape => shape.Shape.FillColor == OfficeColor.FromRgb(51, 102, 204));
        Assert.Contains(page.GetRenderCapabilityDiagnostics(),
            diagnostic => diagnostic.Code == PdfRenderCapabilities.OutputIntentTransparencyId);
    }

    [Fact]
    public void RenderPage_IgnoresTransparencyInsideHiddenOptionalContent() {
        byte[] profileBytes = IccMabTestProfiles.CreateRgbXyz16WithDistinctOutputIntents();
        byte[] pdf = BuildPdf(
            profileBytes,
            "0.2 0.4 0.8 rg 10 10 20 20 re f /OC /Hidden BDC /Transparent gs 40 40 20 20 re f EMC",
            resources:
                "/Properties << /Hidden 7 0 R >> " +
                "/ExtGState << /Transparent << /Type /ExtGState /ca 0.5 >> >>",
            extraObjects: "7 0 obj\n<< /Type /OCG /Name (Hidden) >>\nendobj\n",
            catalogEntries:
                "/OCProperties << /OCGs [7 0 R] /D << /BaseState /ON /OFF [7 0 R] >> >>");
        PdfReadPage page = PdfReadDocument.Open(pdf).Pages[0];
        OfficeColor expected = ExpectedOutputConversion(
            profileBytes,
            OfficeColor.FromRgb(51, 102, 204),
            OfficeIccRenderingIntent.RelativeColorimetric);

        OfficeColor actual = FindSingleShapeColor(PdfPageImageRenderer.RenderPage(pdf));

        Assert.Equal(expected, actual);
        Assert.DoesNotContain(
            page.GetRenderCapabilityDiagnostics(),
            diagnostic => diagnostic.Code == PdfRenderCapabilities.OutputIntentTransparencyId);
    }

    [Fact]
    public void RenderPage_IgnoresTransparencyStateOverwrittenBeforePaint() {
        byte[] profileBytes = IccMabTestProfiles.CreateRgbXyz16WithDistinctOutputIntents();
        byte[] pdf = BuildPdf(
            profileBytes,
            "0.2 0.4 0.8 rg /Transparent gs /Opaque gs 10 10 20 20 re f",
            resources:
                "/ExtGState << " +
                "/Transparent << /Type /ExtGState /ca 0.5 >> " +
                "/Opaque << /Type /ExtGState /ca 1 >> >>");
        PdfReadPage page = PdfReadDocument.Open(pdf).Pages[0];
        OfficeColor expected = ExpectedOutputConversion(
            profileBytes,
            OfficeColor.FromRgb(51, 102, 204),
            OfficeIccRenderingIntent.RelativeColorimetric);

        OfficeColor actual = FindSingleShapeColor(PdfPageImageRenderer.RenderPage(pdf));

        Assert.Equal(expected, actual);
        Assert.DoesNotContain(
            page.GetRenderCapabilityDiagnostics(),
            diagnostic => diagnostic.Code == PdfRenderCapabilities.OutputIntentTransparencyId);
    }

    [Fact]
    public void RenderPage_DoesNotHideTransparencyInsideMalformedMarkedContent() {
        byte[] profileBytes = IccMabTestProfiles.CreateRgbXyz16WithDistinctOutputIntents();
        byte[] pdf = BuildPdf(
            profileBytes,
            "0.2 0.4 0.8 rg 10 10 20 20 re f /OC BDC /Transparent gs 40 40 20 20 re f EMC",
            resources: "/ExtGState << /Transparent << /Type /ExtGState /ca 0.5 >> >>");
        PdfReadPage page = PdfReadDocument.Open(pdf).Pages[0];

        OfficeColor[] colors = PdfPageImageRenderer.RenderPage(pdf).Shapes
            .Where(shape => shape.Shape.FillColor.HasValue)
            .Select(shape => shape.Shape.FillColor!.Value)
            .ToArray();

        Assert.NotEmpty(colors);
        Assert.All(colors, color => Assert.Equal(OfficeColor.FromRgb(51, 102, 204), color));
        Assert.Contains(
            page.GetRenderCapabilityDiagnostics(),
            diagnostic => diagnostic.Code == PdfRenderCapabilities.OutputIntentTransparencyId);
    }

    [Fact]
    public void RenderPage_DiagnosesPageTransparencyGroupBeforeSoftProofing() {
        byte[] profileBytes = IccMabTestProfiles.CreateRgbXyz16WithDistinctOutputIntents();
        byte[] pdf = BuildPdf(
            profileBytes,
            "0.2 0.4 0.8 rg 10 10 20 20 re f",
            pageEntries: "/Group << /S /Transparency /CS /DeviceRGB >>");
        PdfReadPage page = PdfReadDocument.Open(pdf).Pages[0];

        OfficeColor color = FindSingleShapeColor(PdfPageImageRenderer.RenderPage(pdf));

        Assert.Equal(OfficeColor.FromRgb(51, 102, 204), color);
        Assert.Contains(page.GetRenderCapabilityDiagnostics(),
            diagnostic => diagnostic.Code == PdfRenderCapabilities.OutputIntentTransparencyId);
    }

    [Fact]
    public void RenderPage_ResolvesIndirectTilingPatternTypeBeforeTransparencyInspection() {
        byte[] profileBytes = IccMabTestProfiles.CreateRgbXyz16WithDistinctOutputIntents();
        const string patternContent = "/GS gs 0 0 10 10 re f";
        string resources = "/Pattern << /P 5 0 R >>";
        string extraObjects =
            "5 0 obj\n<< /Type /Pattern /PatternType 7 0 R /PaintType 1 /TilingType 1 /BBox [0 0 10 10] /XStep 10 /YStep 10 " +
            "/Resources << /ExtGState << /GS << /Type /ExtGState /ca 0.5 >> >> >> /Length " +
            Encoding.ASCII.GetByteCount(patternContent).ToString(CultureInfo.InvariantCulture) +
            " >>\nstream\n" + patternContent + "\nendstream\nendobj\n" +
            "7 0 obj\n1\nendobj\n";
        byte[] pdf = BuildPdf(
            profileBytes,
            "/Pattern cs /P scn 10 10 20 20 re f",
            resources,
            extraObjects);
        PdfReadPage page = PdfReadDocument.Open(pdf).Pages[0];

        _ = PdfPageImageRenderer.RenderPage(pdf);

        Assert.Contains(page.GetRenderCapabilityDiagnostics(),
            diagnostic => diagnostic.Code == PdfRenderCapabilities.OutputIntentTransparencyId);
    }

    [Fact]
    public void RenderPage_UnmatchedRestorePreservesProofedDefaultTextColor() {
        byte[] profileBytes = IccMabTestProfiles.CreateRgbXyz16WithDistinctOutputIntents();
        string resources = "/Font << /F1 << /Type /Font /Subtype /Type1 /BaseFont /Helvetica >> >>";
        byte[] pdf = BuildPdf(profileBytes, "Q BT /F1 12 Tf 10 40 Td (A) Tj ET", resources);
        OfficeColor expected = ExpectedSoftProof(
            profileBytes,
            OfficeColor.Black,
            OfficeIccRenderingIntent.RelativeColorimetric);

        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);

        Assert.Equal(expected, Assert.Single(drawing.Elements.OfType<OfficeDrawingText>()).Color);
    }

    [Fact]
    public void RenderPage_DiagnosesLuminositySoftMaskInsteadOfProofingItsBackdropEarly() {
        byte[] profileBytes = IccMabTestProfiles.CreateRgbXyz16WithDistinctOutputIntents();
        const string maskContent = "1 g 0 0 20 20 re f";
        string resources = "/ExtGState << /GS << /Type /ExtGState /SMask 7 0 R >> >>";
        string extraObjects =
            "5 0 obj\n<< /Type /XObject /Subtype /Form /BBox [0 0 20 20] /Group << /S /Transparency /CS /DeviceRGB >> /Length " +
            Encoding.ASCII.GetByteCount(maskContent).ToString(CultureInfo.InvariantCulture) +
            " >>\nstream\n" + maskContent + "\nendstream\nendobj\n" +
            "7 0 obj\n<< /S /Luminosity /G 5 0 R /BC [0.1 0.2 0.3] >>\nendobj\n";
        byte[] pdf = BuildPdf(
            profileBytes,
            "0.2 0.4 0.8 rg /GS gs 10 10 20 20 re f",
            resources,
            extraObjects);
        PdfReadPage page = PdfReadDocument.Open(pdf).Pages[0];

        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);

        Assert.Equal(OfficeColor.FromRgb(51, 102, 204), FindSingleShapeColor(drawing));
        Assert.Contains(page.GetRenderCapabilityDiagnostics(),
            diagnostic => diagnostic.Code == PdfRenderCapabilities.OutputIntentTransparencyId);
    }

    [Fact]
    public void RenderPage_DiagnosesStencilImageMaskBeforeApplyingOutputIntent() {
        byte[] profileBytes = IccMabTestProfiles.CreateRgbXyz16WithDistinctOutputIntents();
        string resources = "/XObject << /Im 5 0 R >>";
        string extraObjects =
            "5 0 obj\n<< /Type /XObject /Subtype /Image /Width 1 /Height 1 /ImageMask true /BitsPerComponent 1 /Length 1 >>\nstream\n@\nendstream\nendobj\n";
        byte[] pdf = BuildPdf(
            profileBytes,
            "0.2 0.4 0.8 rg q 20 0 0 20 10 10 cm /Im Do Q",
            resources,
            extraObjects);
        PdfReadPage page = PdfReadDocument.Open(pdf).Pages[0];

        _ = PdfPageImageRenderer.RenderPage(pdf);

        Assert.Contains(page.GetRenderCapabilityDiagnostics(),
            diagnostic => diagnostic.Code == PdfRenderCapabilities.OutputIntentTransparencyId);
    }

    [Theory]
    [InlineData("99 0 R")]
    [InlineData("/NotAnOutputIntent")]
    public void InspectorPreservesIncompleteOutputIntentArraySignal(string malformedEntry) {
        byte[] profileBytes = IccMabTestProfiles.CreateCmykLab8Bidirectional();
        string outputIntents =
            "[<< /Type /OutputIntent /S /GTS_PDFX /OutputConditionIdentifier (FOGRA51) /DestOutputProfile 6 0 R >> " +
            malformedEntry + "]";
        byte[] pdf = BuildPdf(profileBytes, string.Empty, outputIntents: outputIntents);

        PdfReadDocument document = PdfReadDocument.Open(pdf);
        PdfDocumentInfo info = PdfInspector.Inspect(pdf);

        Assert.Single(document.OutputIntents);
        Assert.False(document.OutputIntentsAreComplete);
        Assert.Single(info.OutputIntents);
        Assert.False(info.OutputIntentsAreComplete);
        PdfComplianceReadinessReport report = PdfComplianceAnalyzer.AssessReadback(PdfComplianceProfile.PdfX4, pdf);
        Assert.Equal(
            PdfComplianceRequirementStatus.Missing,
            report.FindRequirement("readback-pdfx-output-intent")!.Status);
    }

    [Fact]
    public void RenderDiagnostics_RejectsDctThatForcedOutputNormalizationCannotDecode() {
        byte[] profileBytes = IccMabTestProfiles.CreateRgbXyz16WithDistinctOutputIntents();
        byte[] jpeg = AddAdobeTransform(
            OfficeJpegCodec.Encode(
                OfficeRasterImage.FromRgba32(1, 1, new byte[] { 255, 0, 0, 255 }),
                new OfficeJpegEncodeOptions { Quality = 100, Subsampling = OfficeJpegSubsampling.Y444 }),
            2);
        byte[] pdf = BuildImagePdf(profileBytes, "/DeviceRGB", jpeg, "/Filter /DCTDecode");
        PdfReadPage page = PdfReadDocument.Open(pdf).Pages[0];

        Assert.False(Assert.Single(PdfImageExtractor.ExtractImages(pdf)).IsImageFile);
        Assert.Contains(page.GetRenderCapabilityDiagnostics(),
            diagnostic => diagnostic.Code == PdfRenderCapabilities.ColorSpaceId);
    }

    private static OfficeColor ExpectedOutputConversion(
        byte[] profileBytes,
        OfficeColor source,
        OfficeIccRenderingIntent intent) {
        Assert.True(OfficeIccColorProfile.TryCreate(profileBytes, out OfficeIccColorProfile? profile));
        Assert.NotNull(profile);
        Assert.True(profile!.TryConvert(
            new[] { source.R / 255D, source.G / 255D, source.B / 255D },
            intent,
            out OfficeColor expected));
        return expected;
    }

    private static PdfOutputIntentColorTransform CreateOutputIntentTransform(byte[] profileBytes) {
        var profile = new PdfStream(new PdfDictionary(), profileBytes);
        var outputIntent = new PdfDictionary();
        outputIntent.Items["DestOutputProfile"] = profile;
        var outputIntents = new PdfArray();
        outputIntents.Items.Add(outputIntent);
        var catalog = new PdfDictionary();
        catalog.Items["OutputIntents"] = outputIntents;
        return Assert.IsType<PdfOutputIntentColorTransform>(
            PdfOutputIntentColorTransform.TryCreate(
                catalog,
                new Dictionary<int, PdfIndirectObject>(),
                profileBytes.Length));
    }

    private static PdfArray NumberArray(params double[] values) {
        var array = new PdfArray();
        foreach (double value in values) array.Items.Add(new PdfNumber(value));
        return array;
    }

    private static OfficeColor ExpectedSoftProof(
        byte[] profileBytes,
        OfficeColor source,
        OfficeIccRenderingIntent intent) {
        Assert.True(OfficeIccColorProfile.TryCreate(profileBytes, out OfficeIccColorProfile? profile));
        Assert.NotNull(profile);
        Assert.True(profile!.TrySoftProof(source, intent, out OfficeColor expected));
        return expected;
    }

    private static OfficeIccRenderingIntent ParseIntent(string name) =>
        name == "Perceptual"
            ? OfficeIccRenderingIntent.Perceptual
            : OfficeIccRenderingIntent.RelativeColorimetric;

    private static OfficeColor ReadSingleExtractedPixel(byte[] pdf) {
        PdfExtractedImage image = Assert.Single(PdfImageExtractor.ExtractImages(pdf));
        Assert.True(image.IsImageFile);
        Assert.Equal("png", image.FileExtension);
        Assert.True(OfficePngReader.TryDecode(image.Bytes, out OfficeRasterImage? raster));
        return raster!.GetPixel(0, 0);
    }

    private static byte[] BuildImagePdf(
        byte[] profileBytes,
        string imageColorSpace,
        byte[] imageSamples,
        string imageEntries,
        int width = 1) {
        byte[] contentBytes = Encoding.ASCII.GetBytes("q 20 0 0 20 10 10 cm /Im Do Q");
        using var output = new MemoryStream();
        WriteAscii(output, "%PDF-1.7\n");
        WriteAscii(output, "1 0 obj\n<< /Type /Catalog /Pages 2 0 R /OutputIntents [<< /Type /OutputIntent /S /GTS_PDFA1 /DestOutputProfile 6 0 R >>] >>\nendobj\n");
        WriteAscii(output, "2 0 obj\n<< /Type /Pages /Count 1 /Kids [3 0 R] /MediaBox [0 0 100 100] >>\nendobj\n");
        WriteAscii(output, "3 0 obj\n<< /Type /Page /Parent 2 0 R /Resources << /XObject << /Im 5 0 R >> >> /Contents 4 0 R >>\nendobj\n");
        WriteAscii(output, "4 0 obj\n<< /Length " + contentBytes.Length.ToString(CultureInfo.InvariantCulture) + " >>\nstream\n");
        output.Write(contentBytes, 0, contentBytes.Length);
        WriteAscii(output, "\nendstream\nendobj\n");
        WriteAscii(
            output,
            "5 0 obj\n<< /Type /XObject /Subtype /Image /Width " + width.ToString(CultureInfo.InvariantCulture) +
            " /Height 1 /BitsPerComponent 8 /ColorSpace " +
            imageColorSpace + " " + imageEntries + " /Length " +
            imageSamples.Length.ToString(CultureInfo.InvariantCulture) + " >>\nstream\n");
        output.Write(imageSamples, 0, imageSamples.Length);
        WriteAscii(output, "\nendstream\nendobj\n");
        WriteAscii(output, "6 0 obj\n<< /Length " + profileBytes.Length.ToString(CultureInfo.InvariantCulture) + " >>\nstream\n");
        output.Write(profileBytes, 0, profileBytes.Length);
        WriteAscii(output, "\nendstream\nendobj\ntrailer\n<< /Root 1 0 R >>\n%%EOF\n");
        return output.ToArray();
    }

    private static byte[] BuildPdf(
        byte[] profileBytes,
        string content,
        string resources = "",
        string extraObjects = "",
        string profileEntries = "",
        string? outputIntents = null,
        string pageEntries = "",
        string catalogEntries = "") {
        byte[] contentBytes = Encoding.ASCII.GetBytes(content);
        using var output = new MemoryStream();
        WriteAscii(output, "%PDF-1.7\n");
        WriteAscii(output, "1 0 obj\n<< /Type /Catalog /Pages 2 0 R " + catalogEntries + " /OutputIntents " +
            (outputIntents ?? "[<< /Type /OutputIntent /S /GTS_PDFA1 /DestOutputProfile 6 0 R >>]") +
            " >>\nendobj\n");
        WriteAscii(output, "2 0 obj\n<< /Type /Pages /Count 1 /Kids [3 0 R] /MediaBox [0 0 100 100] >>\nendobj\n");
        WriteAscii(output, "3 0 obj\n<< /Type /Page /Parent 2 0 R /Resources << " + resources + " >> " + pageEntries + " /Contents 4 0 R >>\nendobj\n");
        WriteAscii(output, "4 0 obj\n<< /Length " + contentBytes.Length.ToString(CultureInfo.InvariantCulture) + " >>\nstream\n");
        output.Write(contentBytes, 0, contentBytes.Length);
        WriteAscii(output, "\nendstream\nendobj\n");
        WriteAscii(output, extraObjects);
        WriteAscii(output, "6 0 obj\n<< " + profileEntries + " /Length " + profileBytes.Length.ToString(CultureInfo.InvariantCulture) + " >>\nstream\n");
        output.Write(profileBytes, 0, profileBytes.Length);
        WriteAscii(output, "\nendstream\nendobj\ntrailer\n<< /Root 1 0 R >>\n%%EOF\n");
        return output.ToArray();
    }

    private static byte[] BuildPdfWithTwoOutputProfiles(byte[] profileBytes, bool indirectProfileParameters = false) {
        using var output = new MemoryStream();
        WriteAscii(output, "%PDF-1.7\n");
        WriteAscii(output, "1 0 obj\n<< /Type /Catalog /Pages 2 0 R /OutputIntents [" +
            "<< /Type /OutputIntent /S /GTS_PDFA1 /DestOutputProfile 5 0 R >> " +
            "<< /Type /OutputIntent /S /GTS_PDFA1 /DestOutputProfile 6 0 R >>] >>\nendobj\n");
        WriteAscii(output, "2 0 obj\n<< /Type /Pages /Count 1 /Kids [3 0 R] /MediaBox [0 0 100 100] >>\nendobj\n");
        WriteAscii(output, "3 0 obj\n<< /Type /Page /Parent 2 0 R /Contents 4 0 R >>\nendobj\n");
        WriteAscii(output, "4 0 obj\n<< /Length 0 >>\nstream\n\nendstream\nendobj\n");
        for (int objectNumber = 5; objectNumber <= 6; objectNumber++) {
            bool useIndirectParameters = objectNumber == 6 && indirectProfileParameters;
            byte[] data = useIndirectParameters ? OfficeZlibCodec.Compress(profileBytes) : profileBytes;
            string filter = useIndirectParameters ? " /Filter /FlateDecode /DecodeParms 7 0 R" : string.Empty;
            WriteAscii(output, objectNumber.ToString(CultureInfo.InvariantCulture) + " 0 obj\n<< /Length " +
                data.Length.ToString(CultureInfo.InvariantCulture) + filter + " >>\nstream\n");
            output.Write(data, 0, data.Length);
            WriteAscii(output, "\nendstream\nendobj\n");
        }
        if (indirectProfileParameters) WriteAscii(output, "7 0 obj\n<< /Predictor 1 >>\nendobj\n");
        WriteAscii(output, "trailer\n<< /Root 1 0 R >>\n%%EOF\n");
        return output.ToArray();
    }

    private static void WriteAscii(Stream stream, string value) {
        byte[] bytes = Encoding.ASCII.GetBytes(value);
        stream.Write(bytes, 0, bytes.Length);
    }

    private static OfficeColor FindSingleShapeColor(OfficeDrawing drawing) {
        var colors = new List<OfficeColor>();
        Collect(drawing, colors);
        return Assert.Single(colors);

        static void Collect(OfficeDrawing current, List<OfficeColor> colors) {
            colors.AddRange(current.Shapes.Where(shape => shape.Shape.FillColor.HasValue).Select(shape => shape.Shape.FillColor!.Value));
            foreach (OfficeDrawingGroup group in current.Elements.OfType<OfficeDrawingGroup>()) Collect(group.Drawing, colors);
            foreach (OfficeDrawingEffectGroup group in current.Elements.OfType<OfficeDrawingEffectGroup>()) Collect(group.InnerDrawing, colors);
        }
    }

    private static byte[] AddAdobeTransform(byte[] jpeg, byte transform) {
        byte[] marker = {
            0xFF, 0xEE, 0x00, 0x0E,
            (byte)'A', (byte)'d', (byte)'o', (byte)'b', (byte)'e',
            0x00, 0x64,
            0x00, 0x00,
            0x00, 0x00,
            transform
        };
        var result = new byte[jpeg.Length + marker.Length];
        Buffer.BlockCopy(jpeg, 0, result, 0, 2);
        Buffer.BlockCopy(marker, 0, result, 2, marker.Length);
        Buffer.BlockCopy(jpeg, 2, result, 2 + marker.Length, jpeg.Length - 2);
        return result;
    }
}
