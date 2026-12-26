using System.IO.Compression;
using System.Text;
using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public partial class PdfPageImageRendererTests {
    [Fact]
    public void RenderFailureRespectsThePageDiagnosticCharacterLimit() {
        byte[] pdf = BuildSingleStreamPdf("0 0 10 10 re f");
        PdfPageRenderResult result = Assert.Single(PdfPageImageRenderer.RenderPages(pdf,
            options: new PdfImageExportOptions {
                MaxRasterPixels = 1,
                RasterOverflowBehavior = OfficeRasterOverflowBehavior.Throw,
                MaxDiagnosticCharactersPerPage = 1,
                ContinueOnError = true
            }));

        Assert.False(result.Succeeded);
        Assert.True(result.Diagnostics.Sum(diagnostic => diagnostic.Length) <= 1);
    }

    [Fact]
    public void RenderFailurePreservesTheErrorBeforeCapabilityWarnings() {
        byte[] pdf = BuildSingleStreamPdf("unknownOne\n0 0 10 10 re f");
        PdfPageRenderResult result = Assert.Single(PdfPageImageRenderer.RenderPages(pdf,
            options: new PdfImageExportOptions {
                MaxRasterPixels = 1,
                RasterOverflowBehavior = OfficeRasterOverflowBehavior.Throw,
                MaxDiagnosticCharactersPerPage = 1000,
                ContinueOnError = true
            }));

        Assert.False(result.Succeeded);
        Assert.StartsWith("OfficeLimitExceededException:", result.Diagnostics[0]);
        Assert.Contains(result.Diagnostics, diagnostic => diagnostic.StartsWith("render.operator.unsupported:"));
    }

    [Fact]
    public void RenderCapabilityDiagnosticsStopWhileCollectingDistinctOperators() {
        byte[] pdf = BuildSingleStreamPdf("unknownOne\nunknownTwo\nunknownThree");
        PdfReadPage page = PdfReadDocument.Open(pdf).Pages[0];

        OfficeLimitExceededException error = Assert.Throws<OfficeLimitExceededException>(() =>
            page.GetRenderCapabilityDiagnostics(2, 10_000, System.Threading.CancellationToken.None));

        Assert.Equal(nameof(PdfImageExportOptions.MaxDiagnosticsPerPage), error.LimitName);
    }

    [Fact]
    public void PublicCapabilityScansAndImageExportAcceptRaisedDiagnosticLimits() {
        byte[] pdf = BuildSingleStreamPdf("unknownOne\nunknownTwo");
        PdfDocument document = PdfDocument.Load(pdf);
        var strict = new PdfImageExportOptions { MaxDiagnosticsPerPage = 1 };
        var generous = new PdfImageExportOptions { MaxDiagnosticsPerPage = 3 };

        Assert.Equal(nameof(PdfImageExportOptions.MaxDiagnosticsPerPage), Assert.Throws<OfficeLimitExceededException>(() =>
            document.Reader.RenderCapabilityDiagnostics(1, renderOptions: strict)).LimitName);
        Assert.Equal(nameof(PdfImageExportOptions.MaxDiagnosticsPerPage), Assert.Throws<OfficeLimitExceededException>(() =>
            document.AssessRenderCompatibility(renderOptions: strict)).LimitName);
        Assert.Equal(2, document.Reader.RenderCapabilityDiagnostics(1, renderOptions: generous).Count);
        Assert.Equal(2, document.Render.CapabilityDiagnostics(1, generous).Count);
        Assert.Equal(2, Assert.Single(document.AssessRenderCompatibility(renderOptions: generous).Pages).Diagnostics.Count);

        Assert.Equal(nameof(PdfImageExportOptions.MaxDiagnosticsPerPage), Assert.Throws<OfficeLimitExceededException>(() =>
            document.ToImages(new PdfImageExportOptions { Format = OfficeImageExportFormat.Svg, MaxDiagnosticsPerPage = 1 })).LimitName);
        Assert.Single(document.ToImages(new PdfImageExportOptions { Format = OfficeImageExportFormat.Svg, MaxDiagnosticsPerPage = 3 }));
    }

    [Fact]
    public void RenderCapabilityDiagnosticsDoNotChargeRepeatedOccurrences() {
        byte[] pdf = BuildSingleStreamPdf("unknownOne\nunknownOne\nunknownOne");
        PdfReadPage page = PdfReadDocument.Open(pdf).Pages[0];
        PdfRenderCapabilityDiagnostic first = Assert.Single(page.GetRenderCapabilityDiagnostics());
        int characters = first.Code.Length + first.Capability.Message.Length + first.Subject!.Length + 16;

        PdfRenderCapabilityDiagnostic retained = Assert.Single(
            page.GetRenderCapabilityDiagnostics(1, characters, System.Threading.CancellationToken.None));

        Assert.Equal(first.Code, retained.Code);
        Assert.Equal(first.Subject, retained.Subject);
    }

    [Fact]
    public void RenderPage_AllocatesDirectExtGStateFontAliasAfterDeclaredCollisions() {
        string declared = string.Join(" ", Enumerable.Range(0, 64)
            .Select(index => "/__OfficeIMOExtGStateFont" + index + " 6 0 R"));
        byte[] pdf = BuildSingleStreamPdf(
            "BT /GS1 gs 40 130 Td (Visible) Tj ET",
            "<< /Font << " + declared + " >> /ExtGState << /GS1 5 0 R >> >>",
            "5 0 obj\n<< /Type /ExtGState /Font [7 0 R 18] >>\nendobj",
            "6 0 obj\n<< /Type /Font /Subtype /Type1 /BaseFont /Courier >>\nendobj",
            "7 0 obj\n<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>\nendobj");

        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);

        Assert.Equal("Visible", Assert.Single(drawing.Elements.OfType<OfficeDrawingText>()).Text);
    }

    [Fact]
    public void RenderPage_AllocatesManyDirectExtGStateFontAliases() {
        string states = string.Join(" ", Enumerable.Range(0, 80).Select(index =>
            "/GS" + index + " << /Type /ExtGState /Font [<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >> 18] >>"));
        byte[] pdf = BuildSingleStreamPdf(
            "BT /GS79 gs 40 130 Td (Visible) Tj ET",
            "<< /ExtGState << " + states + " >> >>");

        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);

        Assert.Equal("Visible", Assert.Single(drawing.Elements.OfType<OfficeDrawingText>()).Text);
    }

    [Fact]
    public void RenderCapabilityDiagnosticsStopBeforeRetainingOversizedSubject() {
        byte[] pdf = BuildSingleStreamPdf(new string('q', 1_000));
        PdfReadPage page = PdfReadDocument.Open(pdf).Pages[0];

        OfficeLimitExceededException error = Assert.Throws<OfficeLimitExceededException>(() =>
            page.GetRenderCapabilityDiagnostics(100, 128, System.Threading.CancellationToken.None));

        Assert.Equal(nameof(PdfImageExportOptions.MaxDiagnosticCharactersPerPage), error.LimitName);
    }

    [Fact]
    public void RenderPage_DropsRedundantPageClipFromEditableVectorShape() {
        byte[] pdf = BuildSingleStreamPdf(
            "0 0 240 200 re W n\n0 0 0 RG\n1 w\n20 40 m\n220 40 l\nS");

        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);

        OfficeDrawingShape shape = Assert.Single(drawing.Elements.OfType<OfficeDrawingShape>());
        Assert.Equal(OfficeShapeKind.Line, shape.Shape.Kind);
        Assert.Null(shape.Shape.ClipPath);
        Assert.Empty(drawing.Elements.OfType<OfficeDrawingGroup>());
    }

    [Fact]
    public void RenderPage_DropsRedundantInsetClipFromContainedEditableVectorShape() {
        byte[] pdf = BuildSingleStreamPdf(
            "10 10 220 180 re W n\n0 0 0 RG\n1 w\n20 40 m\n210 40 l\nS");

        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);

        OfficeDrawingShape shape = Assert.Single(drawing.Elements.OfType<OfficeDrawingShape>());
        Assert.Equal(OfficeShapeKind.Line, shape.Shape.Kind);
        Assert.Null(shape.Shape.ClipPath);
        Assert.Empty(drawing.Elements.OfType<OfficeDrawingGroup>());
    }

    [Fact]
    public void RenderPage_PreservesClipThatCutsEditableLineStroke() {
        byte[] pdf = BuildSingleStreamPdf(
            "20 30 200 50 re W n\n0 0 0 RG\n2 w\n20 40 m\n220 40 l\nS");

        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);

        OfficeDrawingGroup group = Assert.Single(drawing.Elements.OfType<OfficeDrawingGroup>());
        Assert.Single(group.Drawing.Elements.OfType<OfficeDrawingShape>());
        Assert.Empty(drawing.Elements.OfType<OfficeDrawingShape>());
    }

    // A large image's group matrix is normalized to its pixel size; SVG keeps those small coefficients exact.
    [Fact]
    public void RenderPageAsSvg_KeepsTheMatrixOfALargeShearedImageExact() {
        const int size = 3000;
        byte[] content = Encoding.ASCII.GetBytes("q 40 0 20 40 10 10 cm /Im1 Do Q");
        byte[] pixels = CompressWithDeflate(new byte[size * size]);
        using var stream = new MemoryStream();
        WriteAscii(stream, "%PDF-1.4\n1 0 obj\n<< /Type /Catalog /Pages 2 0 R >>\nendobj\n");
        WriteAscii(stream, "2 0 obj\n<< /Type /Pages /Count 1 /Kids [3 0 R] /MediaBox [0 0 200 200] >>\nendobj\n");
        WriteAscii(stream, "3 0 obj\n<< /Type /Page /Parent 2 0 R /Resources << /XObject << /Im1 5 0 R >> >> /Contents 4 0 R >>\nendobj\n");
        WriteAscii(stream, "4 0 obj\n<< /Length " + content.Length + " >>\nstream\n");
        stream.Write(content, 0, content.Length);
        WriteAscii(stream, "\nendstream\nendobj\n5 0 obj\n<< /Type /XObject /Subtype /Image /Width 3000 /Height 3000 /ColorSpace /DeviceGray /BitsPerComponent 8 /Filter /FlateDecode /Length " + pixels.Length + " >>\nstream\n");
        stream.Write(pixels, 0, pixels.Length);
        WriteAscii(stream, "\nendstream\nendobj\ntrailer\n<< /Root 1 0 R >>\n%%EOF\n");

        string svg = Encoding.UTF8.GetString(PdfPageImageRenderer.RenderPageAsSvg(stream.ToArray()));

        System.Text.RegularExpressions.Match matrix = System.Text.RegularExpressions.Regex.Match(svg,
            @"matrix\(([^ ]+) ([^ ]+) ([^ ]+) ([^ ]+) [^ ]+ [^)]+\)");
        Assert.True(matrix.Success, "The sheared image is exported with its matrix.");
        double[] values = Enumerable.Range(1, 4).Select(group => double.Parse(matrix.Groups[group].Value, System.Globalization.CultureInfo.InvariantCulture) * size).ToArray();
        // The PDF matrix 40 0 20 40 in the page's y-down drawing space.
        Assert.Equal(40D, values[0], 6);
        Assert.Equal(0D, values[1], 6);
        Assert.Equal(-20D, values[2], 6);
        Assert.Equal(40D, values[3], 6);
    }

    // A sheared image keeps its full matrix: it is painted as a group carrying the shear, not stretched to its bounds.
    [Fact]
    public void RenderPage_PaintsShearedOrdinaryImageThroughItsFullMatrix() {
        string image = BuildStreamObject(5, "<< /Type /XObject /Subtype /Image /Width 1 /Height 1 /ColorSpace /DeviceGray /BitsPerComponent 8", "x");
        byte[] pdf = BuildSingleStreamPdf(
            "q 100 20 0 100 10 10 cm /Im1 Do Q",
            "<< /XObject << /Im1 5 0 R >> >>",
            image);

        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);

        Assert.Empty(drawing.Images);
        OfficeDrawingEffectGroup group = Assert.Single(drawing.Elements.OfType<OfficeDrawingEffectGroup>());
        Assert.Single(group.InnerDrawing.Images);
        Assert.Equal((100D, -20D, 0D, 100D), (group.Transform.M11, group.Transform.M12, group.Transform.M21, group.Transform.M22));
    }

    [Fact]
    public void RenderPage_ProjectsGeneratedPdfContentToSharedDrawingAndImages() {
        byte[] pdf = PdfDocument.Create()
            .Paragraph(p => p.AddText("Managed raster page"))
            .Image(PdfPngTestImages.CreateRgbPng(255, 0, 0), 24, 18, altText: "Proof pixel")
            .ToBytes();

        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);
        byte[] svg = PdfPageImageRenderer.RenderPageAsSvg(pdf);
        byte[] png = PdfPageImageRenderer.RenderPageAsPng(pdf);

        Assert.True(drawing.Width > 0D);
        Assert.True(drawing.Height > 0D);
        string drawingText = string.Concat(drawing.Elements.OfType<OfficeDrawingText>().Select(text => text.Text));
        Assert.Contains("Managed raster page", drawingText, StringComparison.Ordinal);
        Assert.Contains(drawing.Images, image => image.ContentType == "image/png" && image.Bytes.Length > 8);
        // Kerned glyph runs project as separately positioned SVG text fragments.
        string svgText = string.Concat(System.Text.RegularExpressions.Regex.Matches(Encoding.UTF8.GetString(svg), "<text[^>]*>([^<]*)</text>")
            .Cast<System.Text.RegularExpressions.Match>().Select(match => match.Groups[1].Value));
        Assert.Contains("Managed", svgText, StringComparison.Ordinal);
        Assert.Contains("raster", svgText, StringComparison.Ordinal);
        Assert.Contains("page", svgText, StringComparison.Ordinal);
        AssertPngSignature(png);
    }

    [Fact]
    public void RenderPage_ProjectsDeviceCmykImageXObjectAsPng() {
        byte[] cmykPixels = {
            255, 0, 0, 0,
            0, 255, 0, 0
        };
        byte[] pdf = BuildSingleStreamPdfWithBinaryImageXObject(CompressWithDeflate(cmykPixels));

        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);

        var image = Assert.Single(drawing.Images);
        Assert.Equal("image/png", image.ContentType);
        AssertPngSignature(image.Bytes);
        Assert.Equal(new byte[] { 0, 0, 173, 239, 236, 0, 140 }, PdfPngTestImages.DecodeStoredPngIdat(image.Bytes));
    }

    [Fact]
    public void RenderPage_ProjectsDeviceCmykImageXObjectSoftMaskAsPngAlpha() {
        byte[] pdf = BuildSingleStreamPdfWithBinaryImageXObject(
            CompressWithDeflate(new byte[] { 0, 0, 255, 0 }),
            CompressWithDeflate(new byte[] { 128 }));

        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);

        var image = Assert.Single(drawing.Images);
        Assert.Equal("image/png", image.ContentType);
        Assert.Equal(6, PdfPngTestImages.ReadPngColorType(image.Bytes));
        Assert.Equal(new byte[] { 0, 255, 242, 0, 128 }, PdfPngTestImages.DecodeStoredPngIdat(image.Bytes));
    }

    [Fact]
    public void RenderPage_AppliesImageXObjectSoftMaskDecodeArrayAsPngAlpha() {
        byte[] pdf = BuildSingleStreamPdfWithBinaryImageXObject(
            CompressWithDeflate(new byte[] { 255, 0, 0 }),
            CompressWithDeflate(new byte[] { 0 }),
            colorSpace: "/DeviceRGB",
            softMaskExtraEntries: " /Decode [1 0]");

        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);

        var image = Assert.Single(drawing.Images);
        Assert.Equal("image/png", image.ContentType);
        Assert.Equal(6, PdfPngTestImages.ReadPngColorType(image.Bytes));
        Assert.Equal(new byte[] { 0, 255, 0, 0, 255 }, PdfPngTestImages.DecodeStoredPngIdat(image.Bytes));
    }

    [Fact]
    public void RenderPage_AppliesAscii85FlateSoftMaskAsPngAlpha() {
        byte[] softMaskCompressed = CompressWithDeflate(new byte[] { 128 });
        byte[] softMaskEncoded = Encoding.ASCII.GetBytes(EncodeAscii85(softMaskCompressed));
        byte[] pdf = BuildSingleStreamPdfWithBinaryImageXObject(
            CompressWithDeflate(new byte[] { 0, 255, 0 }),
            softMaskEncoded,
            colorSpace: "/DeviceRGB",
            imageWidth: 1,
            softMaskFilterEntry: "/Filter [/ASCII85Decode /FlateDecode]");

        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);

        var image = Assert.Single(drawing.Images);
        Assert.Equal("image/png", image.ContentType);
        Assert.Equal(6, PdfPngTestImages.ReadPngColorType(image.Bytes));
        Assert.Equal(new byte[] { 0, 0, 255, 0, 128 }, PdfPngTestImages.DecodeStoredPngIdat(image.Bytes));
    }

    [Fact]
    public void RenderPage_TreatsSoftMaskNoneAsUnmaskedImage() {
        byte[] pdf = BuildSingleStreamPdfWithBinaryImageXObject(
            CompressWithDeflate(new byte[] { 255, 0, 0 }),
            colorSpace: "/DeviceRGB",
            imageWidth: 1,
            extraImageEntries: " /SMask /None");

        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);

        var image = Assert.Single(drawing.Images);
        Assert.Equal("image/png", image.ContentType);
        Assert.Equal(2, PdfPngTestImages.ReadPngColorType(image.Bytes));
        Assert.Equal(new byte[] { 0, 255, 0, 0 }, PdfPngTestImages.DecodeStoredPngIdat(image.Bytes));
    }

    [Fact]
    public void RenderPage_RendersBaseJpegImageXObjectWithUnresolvedSoftMask() {
        byte[] pdf = BuildSingleStreamPdfWithBinaryImageXObject(
            CreateMinimalJpeg(1, 1),
            CompressWithDeflate(new byte[] { 128 }),
            colorSpace: "/DeviceRGB",
            imageWidth: 1,
            imageFilterEntry: "/Filter /DCTDecode");

        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);

        var image = Assert.Single(drawing.Images);
        Assert.Equal("image/jpeg", image.ContentType);
        Assert.Equal(CreateMinimalJpeg(1, 1), image.Bytes);
    }

    [Fact]
    public void RenderPageAsPng_DecodesJpegImageXObjectThroughManagedRasterEngine() {
        var raster = new OfficeRasterImage(1, 1, OfficeColor.FromRgb(12, 34, 56));
        byte[] pdf = BuildSingleStreamPdfWithBinaryImageXObject(
            OfficeJpegCodec.Encode(raster, new OfficeJpegEncodeOptions { Quality = 100 }),
            colorSpace: "/DeviceRGB",
            imageWidth: 1,
            imageFilterEntry: "/Filter /DCTDecode");

        byte[] png = PdfPageImageRenderer.RenderPageAsPng(pdf);

        AssertPngSignature(png);
    }

    [Fact]
    public void RenderPages_DecodesProgressiveArithmeticJpegWithoutCallingOptionalCodec() {
        // libjpeg-turbo 3.2.0 cjpeg -arithmetic -progressive -quality 100, one red RGB pixel.
        // djpeg independently decodes this complete SOF10 fixture to RGB 254,0,0.
        byte[] jpeg = Convert.FromBase64String(
            "/9j/4AAQSkZJRgABAQAAAQABAAD/2wBDAAEBAQEBAQEBAQEBAQEBAQEBAQEBAQEBAQEBAQEBAQEBAQEBAQEBAQEBAQEBAQEBAQEBAQEBAQEBAQEBAQEBAQH/2wBDAQEBAQEBAQEBAQEBAQEBAQEBAQEBAQEBAQEBAQEBAQEBAQEBAQEBAQEBAQEBAQEBAQEBAQEBAQEBAQEBAQEBAQH/ygARCAABAAEDASIAAhEBAxEB/8wABgAQARD/2gAMAwEAAhADEAAAAf8A6AFkoOm0UP/MAAQQBf/aAAgBAQABBQLA/8wABBEF/9oACAEDAQE/AcD/zAAEEQX/2gAIAQIBAT8BwP/MAAQQBf/aAAgBAQAGPwLA/8wABBAF/9oACAEBAAE/IcD/2gAMAwEAAgADAAAAEFD/zAAEEQX/2gAIAQMBAT8QwP/MAAQRBf/aAAgBAgEBPxDA/8wABBAF/9oACAEBAAE/EMD/2Q==");
        byte[] pdf = BuildSingleStreamPdfWithBinaryImageXObject(
            jpeg,
            colorSpace: "/DeviceRGB",
            imageWidth: 1,
            imageFilterEntry: "/Filter /DCTDecode");
        var codec = new TestRasterImageCodec();

        PdfPageRenderResult result = Assert.Single(PdfPageImageRenderer.RenderPages(pdf, options: new PdfImageExportOptions {
            ImageCodec = codec,
            ContinueOnError = false
        }));

        Assert.True(result.Succeeded);
        Assert.False(codec.WasCalled);
        Assert.NotEmpty(result.Bytes!);
    }

    [Fact]
    public void RenderPages_FailsForJpxImageXObjectWithoutJpeg2000Data() {
        byte[] pdf = BuildSingleStreamPdfWithBinaryImageXObject(
            CreateMinimalJpeg(1, 1),
            colorSpace: "/DeviceRGB",
            imageWidth: 1,
            imageFilterEntry: "/Filter /JPXDecode");

        PdfPageRenderResult result = Assert.Single(PdfPageImageRenderer.RenderPages(pdf, new PdfImageExportOptions { ContinueOnError = true }));

        Assert.False(result.Succeeded);
    }

    [Fact]
    public void RenderPages_ProjectsBoundedType3GlyphProgramOnlyWhenInvoked() {
        string type3Font = "5 0 obj\n<< /Type /Font /Subtype /Type3 /Name /FType3 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 6 0 R >> /Encoding << /Type /Encoding /Differences [65 /A] >> /FirstChar 65 /LastChar 65 /Widths [500] /Resources << >> >>\nendobj";
        string charProc = BuildStreamObject(6, "<<", "500 0 d0 0 0 500 700 re f");
        byte[] invoked = BuildSingleStreamPdf("BT /FType3 18 Tf 20 100 Td (A) Tj ET", "<< /Font << /FType3 5 0 R >> >>", type3Font, charProc);
        byte[] unused = BuildSingleStreamPdf("0 0 20 20 re f", "<< /Font << /FType3 5 0 R >> >>", type3Font, charProc);

        PdfPageRenderResult invokedResult = Assert.Single(PdfPageImageRenderer.RenderPages(invoked));
        PdfPageRenderResult unusedResult = Assert.Single(PdfPageImageRenderer.RenderPages(unused));
        OfficeDrawing invokedDrawing = PdfPageImageRenderer.RenderPage(invoked);
        OfficeRasterImage invokedRaster = OfficeDrawingRasterRenderer.Render(invokedDrawing);

        Assert.DoesNotContain(invokedResult.CapabilityDiagnostics, diagnostic => diagnostic.Code == PdfRenderCapabilities.Type3FontSubstitutionId && diagnostic.Subject == "FType3");
        Assert.DoesNotContain(invokedResult.CapabilityDiagnostics, diagnostic => diagnostic.Code == PdfRenderCapabilities.FontSubstitutionId && diagnostic.Subject == "FType3");
        Assert.DoesNotContain(unusedResult.CapabilityDiagnostics, diagnostic => diagnostic.Subject == "FType3");
        Assert.Empty(invokedDrawing.Elements.OfType<OfficeDrawingText>());
        Assert.Contains(invokedDrawing.Elements, element => element is OfficeDrawingShape);
        Assert.Equal(OfficeColor.Black, invokedRaster.GetPixel(24, 94));
        Assert.Equal(OfficeColor.Transparent, invokedRaster.GetPixel(31, 94));
    }

    [Fact]
    public void RenderPage_UsesOuterColorForUncoloredType3GlyphProgram() {
        string type3Font = "5 0 obj\n<< /Type /Font /Subtype /Type3 /PaintType 2 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 6 0 R >> /Encoding << /Differences [65 /A] >> /FirstChar 65 /LastChar 65 /Widths [500] /Resources << >> >>\nendobj";
        string charProc = BuildStreamObject(6, "<<", "500 0 d0 1 0 0 rg 0 0 500 700 re f");
        byte[] pdf = BuildSingleStreamPdf("0 0 1 rg BT /FType3 18 Tf 20 100 Td (A) Tj ET", "<< /Font << /FType3 5 0 R >> >>", type3Font, charProc);

        OfficeRasterImage raster = OfficeDrawingRasterRenderer.Render(PdfPageImageRenderer.RenderPage(pdf));

        Assert.Equal(OfficeColor.Blue, raster.GetPixel(24, 94));
    }

    [Fact]
    public void RenderPage_PreservesGlyphColorForColoredType3GlyphProgram() {
        string type3Font = "5 0 obj\n<< /Type /Font /Subtype /Type3 /PaintType 1 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 6 0 R >> /Encoding << /Differences [65 /A] >> /FirstChar 65 /LastChar 65 /Widths [500] /Resources << >> >>\nendobj";
        string charProc = BuildStreamObject(6, "<<", "500 0 d0 1 0 0 rg 0 0 500 700 re f");
        byte[] pdf = BuildSingleStreamPdf("0 0 1 rg BT /FType3 18 Tf 20 100 Td (A) Tj ET", "<< /Font << /FType3 5 0 R >> >>", type3Font, charProc);

        OfficeRasterImage raster = OfficeDrawingRasterRenderer.Render(PdfPageImageRenderer.RenderPage(pdf));

        Assert.Equal(OfficeColor.Red, raster.GetPixel(24, 94));
    }

    [Theory]
    [InlineData(1, true)]
    [InlineData(3, false)]
    public void RenderPage_Type3GlyphPaintingFollowsOnlyTheInvisibleTextRenderingMode(int mode, bool painted) {
        string type3Font = "5 0 obj\n<< /Type /Font /Subtype /Type3 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 6 0 R >> /Encoding << /Differences [65 /A] >> /FirstChar 65 /LastChar 65 /Widths [500] /Resources << >> >>\nendobj";
        string charProc = BuildStreamObject(6, "<<", "500 0 d0 0 0 500 700 re f");
        byte[] pdf = BuildSingleStreamPdf("BT /FType3 18 Tf " + mode + " Tr 20 100 Td (A) Tj ET", "<< /Font << /FType3 5 0 R >> >>", type3Font, charProc);

        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);
        OfficeRasterImage raster = OfficeDrawingRasterRenderer.Render(drawing);

        Assert.Empty(drawing.Elements.OfType<OfficeDrawingText>());
        Assert.Equal(painted ? OfficeColor.Black : OfficeColor.Transparent, raster.GetPixel(24, 94));
    }

    [Fact]
    public void RenderPage_PositionsType3GlyphsFromDeclaredWidths() {
        string type3Font = "5 0 obj\n<< /Type /Font /Subtype /Type3 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 6 0 R /B 7 0 R >> /Encoding << /Differences [65 /A /B] >> /FirstChar 65 /LastChar 66 /Widths [1000 500] /Resources << >> >>\nendobj";
        string glyphA = BuildStreamObject(6, "<<", "1000 0 d0 0 0 500 700 re f");
        string glyphB = BuildStreamObject(7, "<<", "500 0 d0 0 0 500 700 re f");
        byte[] pdf = BuildSingleStreamPdf("BT /FType3 18 Tf 20 100 Td (AB) Tj ET", "<< /Font << /FType3 5 0 R >> >>", type3Font, glyphA, glyphB);

        OfficeRasterImage raster = OfficeDrawingRasterRenderer.Render(PdfPageImageRenderer.RenderPage(pdf));

        Assert.Equal(OfficeColor.Black, raster.GetPixel(24, 94));
        Assert.Equal(OfficeColor.Transparent, raster.GetPixel(32, 94));
        Assert.Equal(OfficeColor.Black, raster.GetPixel(42, 94));
    }

    [Fact]
    public void RenderPage_AppliesType3FontMatrixToGlyphAdvance() {
        string type3Font = "5 0 obj\n<< /Type /Font /Subtype /Type3 /FontBBox [0 0 500 700] /FontMatrix [0.002 0 0 0.001 0 0] /CharProcs << /A 6 0 R /B 7 0 R >> /Encoding << /Differences [65 /A /B] >> /FirstChar 65 /LastChar 66 /Widths [500 500] /Resources << >> >>\nendobj";
        string glyphA = BuildStreamObject(6, "<<", "500 0 d0 0 0 250 700 re f");
        string glyphB = BuildStreamObject(7, "<<", "500 0 d0 0 0 250 700 re f");
        byte[] pdf = BuildSingleStreamPdf("BT /FType3 18 Tf 20 100 Td (AB) Tj ET", "<< /Font << /FType3 5 0 R >> >>", type3Font, glyphA, glyphB);

        OfficeRasterImage raster = OfficeDrawingRasterRenderer.Render(PdfPageImageRenderer.RenderPage(pdf));

        Assert.Equal(OfficeColor.Black, raster.GetPixel(24, 94));
        Assert.Equal(OfficeColor.Transparent, raster.GetPixel(32, 94));
        Assert.Equal(OfficeColor.Black, raster.GetPixel(42, 94));
    }

    [Fact]
    public void RenderPages_FallsBackAndReportsMissingType3GlyphProgram() {
        string type3Font = "5 0 obj\n<< /Type /Font /Subtype /Type3 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 6 0 R >> /Encoding << /Differences [65 /A /B] >> /FirstChar 65 /LastChar 66 /Widths [500 500] /Resources << >> >>\nendobj";
        string glyphA = BuildStreamObject(6, "<<", "500 0 d0 0 0 500 700 re f");
        byte[] pdf = BuildSingleStreamPdf("BT /FType3 18 Tf 20 100 Td (B) Tj ET", "<< /Font << /FType3 5 0 R >> >>", type3Font, glyphA);

        PdfPageRenderResult result = Assert.Single(PdfPageImageRenderer.RenderPages(pdf));
        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);

        Assert.Contains(result.CapabilityDiagnostics, diagnostic => diagnostic.Code == PdfRenderCapabilities.Type3FontSubstitutionId && diagnostic.Subject == "FType3");
        Assert.Single(drawing.Elements.OfType<OfficeDrawingText>());
        Assert.DoesNotContain(drawing.Elements, element => element is OfficeDrawingShape);
    }

    [Fact]
    public void RenderPage_ProjectsFormXObjectInsideType3GlyphProgram() {
        string type3Font = "5 0 obj\n<< /Type /Font /Subtype /Type3 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 6 0 R >> /Encoding << /Differences [65 /A] >> /FirstChar 65 /LastChar 65 /Widths [500] /Resources << /XObject << /Fm1 7 0 R >> >> >>\nendobj";
        string glyphA = BuildStreamObject(6, "<<", "500 0 d0 /Fm1 Do");
        string form = BuildStreamObject(7, "<< /Type /XObject /Subtype /Form /BBox [0 0 500 700] /Resources << >>", "0 0 500 700 re f");
        byte[] pdf = BuildSingleStreamPdf("BT /FType3 18 Tf 20 100 Td (A) Tj ET", "<< /Font << /FType3 5 0 R >> >>", type3Font, glyphA, form);

        OfficeRasterImage raster = OfficeDrawingRasterRenderer.Render(PdfPageImageRenderer.RenderPage(pdf));

        Assert.Equal(OfficeColor.Black, raster.GetPixel(24, 94));
    }

    [Fact]
    public void RenderPage_ScalesType3GlyphStrokeWidthIntoPageSpace() {
        string type3Font = "5 0 obj\n<< /Type /Font /Subtype /Type3 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 6 0 R >> /Encoding << /Differences [65 /A] >> /FirstChar 65 /LastChar 65 /Widths [500] /Resources << >> >>\nendobj";
        string glyphA = BuildStreamObject(6, "<<", "500 0 d0 1 j 50 w 0 0 500 700 re S");
        byte[] pdf = BuildSingleStreamPdf("BT /FType3 18 Tf 20 100 Td (A) Tj ET", "<< /Font << /FType3 5 0 R >> >>", type3Font, glyphA);

        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);

        OfficeDrawingShape shape = Assert.Single(drawing.Shapes);
        Assert.Equal(0.9D, shape.Shape.StrokeWidth, 6);
    }

    [Fact]
    public void RenderPage_ScalesExplicitQuarterUnitType3StrokeInsteadOfTreatingItAsHairline() {
        string type3Font = "5 0 obj\n<< /Type /Font /Subtype /Type3 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 6 0 R >> /Encoding << /Differences [65 /A] >> /FirstChar 65 /LastChar 65 /Widths [500] /Resources << >> >>\nendobj";
        string glyphA = BuildStreamObject(6, "<<", "500 0 d0 1 j 0.25 w 0 0 500 700 re S");
        byte[] pdf = BuildSingleStreamPdf("BT /FType3 18 Tf 20 100 Td (A) Tj ET", "<< /Font << /FType3 5 0 R >> >>", type3Font, glyphA);

        OfficeDrawingShape shape = Assert.Single(PdfPageImageRenderer.RenderPage(pdf).Shapes);

        Assert.Equal(0.0045D, shape.Shape.StrokeWidth, 6);
    }

    [Fact]
    public void RenderPage_PreservesType3HairlineAsDrawableDeviceWidth() {
        string type3Font = "5 0 obj\n<< /Type /Font /Subtype /Type3 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 6 0 R >> /Encoding << /Differences [65 /A] >> /FirstChar 65 /LastChar 65 /Widths [500] /Resources << >> >>\nendobj";
        string glyphA = BuildStreamObject(6, "<<", "500 0 d0 1 j 0 w 0 0 500 700 re S");
        byte[] pdf = BuildSingleStreamPdf("BT /FType3 18 Tf 20 100 Td (A) Tj ET", "<< /Font << /FType3 5 0 R >> >>", type3Font, glyphA);

        OfficeDrawingShape shape = Assert.Single(PdfPageImageRenderer.RenderPage(pdf).Shapes);

        Assert.Equal(0.25D, shape.Shape.StrokeWidth, 6);
    }

    [Fact]
    public void RenderPage_FailsClosedForNonconformalStrokedType3GlyphProgram() {
        string type3Font = "5 0 obj\n<< /Type /Font /Subtype /Type3 /FontBBox [0 0 500 700] /FontMatrix [0.002 0 0 0.001 0 0] /CharProcs << /A 6 0 R >> /Encoding << /Differences [65 /A] >> /FirstChar 65 /LastChar 65 /Widths [500] /Resources << >> >>\nendobj";
        string glyphA = BuildStreamObject(6, "<<", "500 0 d0 50 w 0 0 500 700 re S");
        byte[] pdf = BuildSingleStreamPdf("BT /FType3 18 Tf 20 100 Td (A) Tj ET", "<< /Font << /FType3 5 0 R >> >>", type3Font, glyphA);

        AssertType3FallsBackWithoutNativeShapes(pdf);
    }

    [Fact]
    public void RenderPage_ProjectsRotatedConformalStrokedType3GlyphProgram() {
        string type3Font = "5 0 obj\n<< /Type /Font /Subtype /Type3 /FontBBox [0 0 500 700] /FontMatrix [0 0.001 -0.001 0 0 0] /CharProcs << /A 6 0 R >> /Encoding << /Differences [65 /A] >> /FirstChar 65 /LastChar 65 /Widths [500] /Resources << >> >>\nendobj";
        string glyphA = BuildStreamObject(6, "<<", "500 0 d0 1 j 50 w 0 0 500 700 re S");
        byte[] pdf = BuildSingleStreamPdf("BT /FType3 18 Tf 120 100 Td (A) Tj ET", "<< /Font << /FType3 5 0 R >> >>", type3Font, glyphA);

        PdfPageRenderResult result = Assert.Single(PdfPageImageRenderer.RenderPages(pdf));
        OfficeDrawingShape shape = Assert.Single(PdfPageImageRenderer.RenderPage(pdf).Shapes);

        Assert.DoesNotContain(result.CapabilityDiagnostics, diagnostic => diagnostic.Code == PdfRenderCapabilities.Type3FontSubstitutionId);
        Assert.Equal(0.9D, shape.Shape.StrokeWidth, 6);
    }

    [Fact]
    public void RenderPage_ScalesNestedType3StrokeWidthExactlyOnce() {
        string outerFont = "5 0 obj\n<< /Type /Font /Subtype /Type3 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 6 0 R >> /Encoding << /Differences [65 /A] >> /FirstChar 65 /LastChar 65 /Widths [500] /Resources << /Font << /FInner 7 0 R >> >> >>\nendobj";
        string outerGlyph = BuildStreamObject(6, "<<", "500 0 d0 BT /FInner 500 Tf (A) Tj ET");
        string innerFont = "7 0 obj\n<< /Type /Font /Subtype /Type3 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 8 0 R >> /Encoding << /Differences [65 /A] >> /FirstChar 65 /LastChar 65 /Widths [500] /Resources << >> >>\nendobj";
        string innerGlyph = BuildStreamObject(8, "<<", "500 0 d0 1 j 50 w 0 0 500 700 re S");
        byte[] pdf = BuildSingleStreamPdf("BT /FType3 18 Tf 20 100 Td (A) Tj ET", "<< /Font << /FType3 5 0 R >> >>", outerFont, outerGlyph, innerFont, innerGlyph);

        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);

        OfficeDrawingShape shape = Assert.Single(drawing.Shapes);
        Assert.Equal(0.45D, shape.Shape.StrokeWidth, 6);
    }

    [Fact]
    public void RenderPage_IncludesNestedFormMatrixWhenScalingType3StrokeWidth() {
        string type3Font = "5 0 obj\n<< /Type /Font /Subtype /Type3 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 6 0 R >> /Encoding << /Differences [65 /A] >> /FirstChar 65 /LastChar 65 /Widths [500] /Resources << /XObject << /Fm1 7 0 R >> >> >>\nendobj";
        string glyphA = BuildStreamObject(6, "<<", "500 0 d0 /Fm1 Do");
        string form = BuildStreamObject(7, "<< /Type /XObject /Subtype /Form /BBox [0 0 250 350] /Matrix [2 0 0 2 0 0] /Resources << >>", "1 j 50 w 0 0 250 350 re S");
        byte[] pdf = BuildSingleStreamPdf("BT /FType3 18 Tf 20 100 Td (A) Tj ET", "<< /Font << /FType3 5 0 R >> >>", type3Font, glyphA, form);

        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);

        OfficeDrawingShape shape = Assert.Single(drawing.Shapes);
        Assert.Equal(1.8D, shape.Shape.StrokeWidth, 6);
    }

    [Fact]
    public void RenderPage_ProjectsIsolatedTransparencyGroupFormInsideType3GlyphProgram() {
        string type3Font = "5 0 obj\n<< /Type /Font /Subtype /Type3 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 6 0 R >> /Encoding << /Differences [65 /A] >> /FirstChar 65 /LastChar 65 /Widths [500] /Resources << /XObject << /Fm1 7 0 R >> >> >>\nendobj";
        string glyphA = BuildStreamObject(6, "<<", "500 0 d0 /Fm1 Do");
        string form = BuildStreamObject(7, "<< /Type /XObject /Subtype /Form /BBox [0 0 500 700] /Group << /Type /Group /S /Transparency /I true /K false /CS /DeviceRGB >> /Resources << >>", "0 0 500 700 re f");
        byte[] pdf = BuildSingleStreamPdf("BT /FType3 18 Tf 20 100 Td (A) Tj ET", "<< /Font << /FType3 5 0 R >> >>", type3Font, glyphA, form);

        PdfPageRenderResult result = Assert.Single(PdfPageImageRenderer.RenderPages(pdf));
        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);
        OfficeDrawingEffectGroup group = Assert.Single(drawing.Elements.OfType<OfficeDrawingEffectGroup>());

        Assert.Single(group.Drawing.Shapes);
        Assert.DoesNotContain(result.CapabilityDiagnostics, diagnostic => diagnostic.Code == PdfRenderCapabilities.Type3FontSubstitutionId);
        Assert.Equal(OfficeColor.Black, OfficeDrawingRasterRenderer.Render(drawing).GetPixel(24, 94));
    }

    [Fact]
    public void RenderPage_ProjectsIndirectTransparencyGroupSubtypeInsideType3GlyphProgram() {
        string type3Font = "5 0 obj\n<< /Type /Font /Subtype /Type3 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 6 0 R >> /Encoding << /Differences [65 /A] >> /FirstChar 65 /LastChar 65 /Widths [500] /Resources << /XObject << /Fm1 7 0 R >> >> >>\nendobj";
        string glyphA = BuildStreamObject(6, "<<", "500 0 d0 /Fm1 Do");
        string form = BuildStreamObject(7, "<< /Type /XObject /Subtype /Form /BBox [0 0 500 700] /Group 8 0 R /Resources << >>", "0 0 500 700 re f");
        string group = "8 0 obj\n<< /Type /Group /S 9 0 R /I true /CS /DeviceRGB >>\nendobj";
        string transparencyName = "9 0 obj\n/Transparency\nendobj";
        byte[] pdf = BuildSingleStreamPdf("BT /FType3 18 Tf 20 100 Td (A) Tj ET", "<< /Font << /FType3 5 0 R >> >>", type3Font, glyphA, form, group, transparencyName);

        PdfPageRenderResult result = Assert.Single(PdfPageImageRenderer.RenderPages(pdf));
        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);

        Assert.Single(drawing.Elements.OfType<OfficeDrawingEffectGroup>());
        Assert.DoesNotContain(result.CapabilityDiagnostics, diagnostic => diagnostic.Code == PdfRenderCapabilities.Type3FontSubstitutionId);
    }

    [Fact]
    public void RenderPage_ProjectsReferenceChainsForType3TransparencyGroupSemantics() {
        string type3Font = "5 0 obj\n<< /Type /Font /Subtype /Type3 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 6 0 R >> /Encoding << /Differences [65 /A] >> /FirstChar 65 /LastChar 65 /Widths [500] /Resources << /XObject << /Fm1 7 0 R >> >> >>\nendobj";
        string glyphA = BuildStreamObject(6, "<<", "500 0 d0 /Fm1 Do");
        string form = BuildStreamObject(7, "<< /Type /XObject /Subtype /Form /BBox [0 0 500 700] /Group 8 0 R /Resources << >>", "0 0 500 700 re f");
        string groupHop = "8 0 obj\n9 0 R\nendobj";
        string group = "9 0 obj\n<< /Type /Group /S 10 0 R /I true /CS /DeviceRGB >>\nendobj";
        string subtypeHop = "10 0 obj\n11 0 R\nendobj";
        string transparencyName = "11 0 obj\n/Transparency\nendobj";
        byte[] pdf = BuildSingleStreamPdf("BT /FType3 18 Tf 20 100 Td (A) Tj ET", "<< /Font << /FType3 5 0 R >> >>", type3Font, glyphA, form, groupHop, group, subtypeHop, transparencyName);

        PdfPageRenderResult result = Assert.Single(PdfPageImageRenderer.RenderPages(pdf));
        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);

        Assert.Single(drawing.Elements.OfType<OfficeDrawingEffectGroup>());
        Assert.DoesNotContain(result.CapabilityDiagnostics, diagnostic => diagnostic.Code == PdfRenderCapabilities.Type3FontSubstitutionId);
    }

    [Fact]
    public void RenderPage_FailsClosedForType3TransparencyGroupWithNestedBlendMode() {
        string type3Font = "5 0 obj\n<< /Type /Font /Subtype /Type3 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 6 0 R >> /Encoding << /Differences [65 /A] >> /FirstChar 65 /LastChar 65 /Widths [500] /Resources << /XObject << /Fm1 7 0 R >> >> >>\nendobj";
        string glyphA = BuildStreamObject(6, "<<", "500 0 d0 /Fm1 Do");
        string form = BuildStreamObject(7, "<< /Type /XObject /Subtype /Form /BBox [0 0 500 700] /Group << /Type /Group /S /Transparency /I true /CS /DeviceRGB >> /Resources << /ExtGState << /Blend 8 0 R >> >>", "/Blend gs 0 0 1 rg 0 0 500 700 re f");
        string graphicsState = "8 0 obj\n<< /Type /ExtGState /BM /Multiply >>\nendobj";
        byte[] pdf = BuildSingleStreamPdf("1 0 0 rg 0 80 100 40 re f BT /FType3 18 Tf 20 100 Td (A) Tj ET", "<< /Font << /FType3 5 0 R >> >>", type3Font, glyphA, form, graphicsState);

        PdfPageRenderResult result = Assert.Single(PdfPageImageRenderer.RenderPages(pdf));
        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);

        Assert.Contains(result.CapabilityDiagnostics, diagnostic => diagnostic.Code == PdfRenderCapabilities.Type3FontSubstitutionId);
        Assert.Empty(drawing.Elements.OfType<OfficeDrawingEffectGroup>());
    }

    [Fact]
    public void RenderPage_ClipsType3TransparencyGroupContentToFormBounds() {
        string type3Font = "5 0 obj\n<< /Type /Font /Subtype /Type3 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 6 0 R >> /Encoding << /Differences [65 /A] >> /FirstChar 65 /LastChar 65 /Widths [500] /Resources << /XObject << /Fm1 7 0 R >> >> >>\nendobj";
        string glyphA = BuildStreamObject(6, "<<", "500 0 d0 /Fm1 Do");
        string form = BuildStreamObject(7, "<< /Type /XObject /Subtype /Form /BBox [0 0 200 700] /Group << /Type /Group /S /Transparency /I true /CS /DeviceRGB >> /Resources << >>", "1 0 0 rg 0 0 500 700 re f");
        byte[] pdf = BuildSingleStreamPdf("BT /FType3 18 Tf 20 100 Td (A) Tj ET", "<< /Font << /FType3 5 0 R >> >>", type3Font, glyphA, form);

        OfficeRasterImage raster = OfficeDrawingRasterRenderer.Render(PdfPageImageRenderer.RenderPage(pdf));

        Assert.Equal(OfficeColor.Red, raster.GetPixel(22, 94));
        Assert.Equal(OfficeColor.Transparent, raster.GetPixel(28, 94));
    }

    [Fact]
    public void RenderPage_KeepsType3TransparencyGroupImageInsideIsolationBoundary() {
        string type3Font = "5 0 obj\n<< /Type /Font /Subtype /Type3 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 6 0 R >> /Encoding << /Differences [65 /A] >> /FirstChar 65 /LastChar 65 /Widths [500] /Resources << /XObject << /Fm1 7 0 R >> >> >>\nendobj";
        string glyphA = BuildStreamObject(6, "<<", "500 0 d0 /Fm1 Do");
        string form = BuildStreamObject(7, "<< /Type /XObject /Subtype /Form /BBox [0 0 500 700] /Group << /Type /Group /S /Transparency /I true /CS /DeviceRGB >> /Resources << /XObject << /Im1 8 0 R >> >>", "q 500 0 0 700 0 0 cm /Im1 Do Q");
        string image = BuildStreamObject(8, "<< /Type /XObject /Subtype /Image /Width 1 /Height 1 /ColorSpace /DeviceGray /BitsPerComponent 8", "x");
        byte[] pdf = BuildSingleStreamPdf("BT /FType3 18 Tf 20 100 Td (A) Tj ET", "<< /Font << /FType3 5 0 R >> >>", type3Font, glyphA, form, image);

        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);
        OfficeDrawingEffectGroup group = Assert.Single(drawing.Elements.OfType<OfficeDrawingEffectGroup>());

        Assert.Empty(drawing.Images);
        Assert.Single(group.Drawing.Images);
    }

    [Fact]
    public void RenderPage_IgnoresZeroOpacityColorImageInsideUncoloredType3Group() {
        string type3Font = "5 0 obj\n<< /Type /Font /Subtype /Type3 /PaintType 2 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 6 0 R >> /Encoding << /Differences [65 /A] >> /FirstChar 65 /LastChar 65 /Widths [500] /Resources << /XObject << /Fm1 7 0 R >> >> >>\nendobj";
        string glyphA = BuildStreamObject(6, "<<", "500 0 d0 /Fm1 Do");
        string form = BuildStreamObject(7, "<< /Type /XObject /Subtype /Form /BBox [0 0 500 700] /Group << /Type /Group /S /Transparency /I true /CS /DeviceRGB >> /Resources << /ExtGState << /Zero 8 0 R >> /XObject << /Im1 9 0 R >> >>", "q /Zero gs 500 0 0 700 0 0 cm /Im1 Do Q 0 0 500 700 re f");
        string zeroOpacity = "8 0 obj\n<< /Type /ExtGState /ca 0 >>\nendobj";
        string image = BuildStreamObject(9, "<< /Type /XObject /Subtype /Image /Width 1 /Height 1 /ColorSpace /DeviceRGB /BitsPerComponent 8", "\0\u00ff\0");
        byte[] pdf = BuildSingleStreamPdf("0 0 1 rg BT /FType3 18 Tf 20 100 Td (A) Tj ET", "<< /Font << /FType3 5 0 R >> >>", type3Font, glyphA, form, zeroOpacity, image);

        PdfPageRenderResult result = Assert.Single(PdfPageImageRenderer.RenderPages(pdf));
        OfficeRasterImage raster = OfficeDrawingRasterRenderer.Render(PdfPageImageRenderer.RenderPage(pdf));

        Assert.DoesNotContain(result.CapabilityDiagnostics, diagnostic => diagnostic.Code == PdfRenderCapabilities.Type3FontSubstitutionId);
        Assert.Equal(OfficeColor.Blue, raster.GetPixel(24, 94));
    }

    [Fact]
    public void RenderPage_IgnoresZeroOpacityAuthoredShadingInsideUncoloredType3Group() {
        string type3Font = "5 0 obj\n<< /Type /Font /Subtype /Type3 /PaintType 2 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 6 0 R >> /Encoding << /Differences [65 /A] >> /FirstChar 65 /LastChar 65 /Widths [500] /Resources << /XObject << /Fm1 7 0 R >> >> >>\nendobj";
        string glyphA = BuildStreamObject(6, "<<", "500 0 d0 /Fm1 Do");
        string form = BuildStreamObject(7, "<< /Type /XObject /Subtype /Form /BBox [0 0 500 700] /Group << /Type /Group /S /Transparency /I true /CS /DeviceRGB >> /Resources << /ExtGState << /Zero 8 0 R >> /Shading << /Sh1 9 0 R >> >>", "q /Zero gs /Sh1 sh Q 0 0 500 700 re f");
        string zeroOpacity = "8 0 obj\n<< /Type /ExtGState /ca 0 >>\nendobj";
        string shading = "9 0 obj\n<< /ShadingType 2 /ColorSpace /DeviceRGB /Coords [0 0 500 0] /Function << /FunctionType 2 /Domain [0 1] /C0 [1 0 0] /C1 [0 0 1] /N 1 >> /Extend [true true] >>\nendobj";
        byte[] pdf = BuildSingleStreamPdf("0 0 1 rg BT /FType3 18 Tf 20 100 Td (A) Tj ET", "<< /Font << /FType3 5 0 R >> >>", type3Font, glyphA, form, zeroOpacity, shading);

        PdfPageRenderResult result = Assert.Single(PdfPageImageRenderer.RenderPages(pdf));
        OfficeRasterImage raster = OfficeDrawingRasterRenderer.Render(PdfPageImageRenderer.RenderPage(pdf));

        Assert.DoesNotContain(result.CapabilityDiagnostics, diagnostic => diagnostic.Code == PdfRenderCapabilities.Type3FontSubstitutionId);
        Assert.Equal(OfficeColor.Blue, raster.GetPixel(24, 94));
    }

    [Fact]
    public void RenderPage_SkipsType3GroupInsideEvenOddClipHole() {
        string type3Font = "5 0 obj\n<< /Type /Font /Subtype /Type3 /PaintType 2 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 6 0 R >> /Encoding << /Differences [65 /A] >> /FirstChar 65 /LastChar 65 /Widths [500] /Resources << /XObject << /Fm1 7 0 R >> >> >>\nendobj";
        string glyphA = BuildStreamObject(6, "<<", "500 0 d0 q 0 0 500 700 re 50 50 250 250 re W* n /Fm1 Do Q 0 0 500 700 re f");
        string form = BuildStreamObject(7, "<< /Type /XObject /Subtype /Form /BBox [100 100 200 200] /Group << /Type /Group /S /Transparency /I true /CS /DeviceRGB >> /Resources << /XObject << /Im1 8 0 R >> >>", "q 100 0 0 100 100 100 cm /Im1 Do Q");
        string image = BuildStreamObject(8, "<< /Type /XObject /Subtype /Image /Width 1 /Height 1 /ColorSpace /DeviceRGB /BitsPerComponent 8", "\0\u00ff\0");
        byte[] pdf = BuildSingleStreamPdf("0 0 1 rg BT /FType3 18 Tf 20 100 Td (A) Tj ET", "<< /Font << /FType3 5 0 R >> >>", type3Font, glyphA, form, image);

        PdfPageRenderResult result = Assert.Single(PdfPageImageRenderer.RenderPages(pdf));
        OfficeRasterImage raster = OfficeDrawingRasterRenderer.Render(PdfPageImageRenderer.RenderPage(pdf));

        Assert.DoesNotContain(result.CapabilityDiagnostics, diagnostic => diagnostic.Code == PdfRenderCapabilities.Type3FontSubstitutionId);
        Assert.Equal(OfficeColor.Blue, raster.GetPixel(24, 94));
    }

    [Fact]
    public void RenderPage_PreservesNestedType3TransparencyGroupBoundaries() {
        string type3Font = "5 0 obj\n<< /Type /Font /Subtype /Type3 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 6 0 R >> /Encoding << /Differences [65 /A] >> /FirstChar 65 /LastChar 65 /Widths [500] /Resources << /XObject << /Fm1 7 0 R >> >> >>\nendobj";
        string glyphA = BuildStreamObject(6, "<<", "500 0 d0 /Fm1 Do");
        string outerForm = BuildStreamObject(7, "<< /Type /XObject /Subtype /Form /BBox [0 0 500 700] /Group << /Type /Group /S /Transparency /I true /CS /DeviceRGB >> /Resources << /XObject << /Fm2 8 0 R >> >>", "/Fm2 Do");
        string innerForm = BuildStreamObject(8, "<< /Type /XObject /Subtype /Form /BBox [0 0 500 700] /Group << /Type /Group /S /Transparency /I true /CS /DeviceRGB >> /Resources << >>", "0 0 500 700 re f");
        byte[] pdf = BuildSingleStreamPdf("BT /FType3 18 Tf 20 100 Td (A) Tj ET", "<< /Font << /FType3 5 0 R >> >>", type3Font, glyphA, outerForm, innerForm);

        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);
        OfficeDrawingEffectGroup outer = Assert.Single(drawing.Elements.OfType<OfficeDrawingEffectGroup>());
        OfficeDrawingEffectGroup inner = Assert.Single(outer.Drawing.Elements.OfType<OfficeDrawingEffectGroup>());

        Assert.Single(inner.Drawing.Shapes);
    }

    [Fact]
    public void RenderPage_PreservesType3TransparencyGroupPaintOrder() {
        string type3Font = "5 0 obj\n<< /Type /Font /Subtype /Type3 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 6 0 R >> /Encoding << /Differences [65 /A] >> /FirstChar 65 /LastChar 65 /Widths [500] /Resources << /XObject << /Fm1 7 0 R >> >> >>\nendobj";
        string glyphA = BuildStreamObject(6, "<<", "500 0 d0 /Fm1 Do 1 0 0 rg 0 0 250 700 re f");
        string form = BuildStreamObject(7, "<< /Type /XObject /Subtype /Form /BBox [0 0 500 700] /Group << /Type /Group /S /Transparency /I true /CS /DeviceRGB >> /Resources << >>", "0 0 1 rg 0 0 500 700 re f");
        byte[] pdf = BuildSingleStreamPdf("BT /FType3 18 Tf 20 100 Td (A) Tj ET", "<< /Font << /FType3 5 0 R >> >>", type3Font, glyphA, form);

        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);

        Assert.IsType<OfficeDrawingEffectGroup>(drawing.Elements[0]);
        Assert.IsType<OfficeDrawingShape>(drawing.Elements[1]);
        OfficeColor pixel = OfficeDrawingRasterRenderer.Render(drawing).GetPixel(22, 94);
        Assert.True(pixel.R > 235 && pixel.G < 20 && pixel.B < 20);
    }

    [Fact]
    public void RenderPage_PreservesCrossKindPaintOrderInsideDeepType3TransparencyGroupForms() {
        string type3Font = "5 0 obj\n<< /Type /Font /Subtype /Type3 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 6 0 R >> /Encoding << /Differences [65 /A] >> /FirstChar 65 /LastChar 65 /Widths [500] /Resources << /XObject << /Group 7 0 R >> >> >>\nendobj";
        string glyphA = BuildStreamObject(6, "<<", "500 0 d0 /Group Do");
        string group = BuildStreamObject(7, "<< /Type /XObject /Subtype /Form /BBox [0 0 500 700] /Group << /Type /Group /S /Transparency /I true /CS /DeviceRGB >> /Resources << /XObject << /Fm1 8 0 R >> >>", "/Fm1 Do");
        string form1 = BuildStreamObject(8, "<< /Type /XObject /Subtype /Form /BBox [0 0 500 700] /Resources << /XObject << /Fm2 9 0 R >> >>", "/Fm2 Do");
        string form2 = BuildStreamObject(9, "<< /Type /XObject /Subtype /Form /BBox [0 0 500 700] /Resources << /XObject << /Im1 10 0 R >> >>", "1 0 0 rg 0 0 500 700 re f q 500 0 0 700 0 0 cm /Im1 Do Q 0 0 1 rg 0 0 500 700 re f");
        string image = BuildStreamObject(10, "<< /Type /XObject /Subtype /Image /Width 1 /Height 1 /ColorSpace /DeviceRGB /BitsPerComponent 8", "\0\u00ff\0");
        byte[] pdf = BuildSingleStreamPdf("BT /FType3 18 Tf 20 100 Td (A) Tj ET", "<< /Font << /FType3 5 0 R >> >>", type3Font, glyphA, group, form1, form2, image);

        PdfPageRenderResult result = Assert.Single(PdfPageImageRenderer.RenderPages(pdf));
        OfficeRasterImage raster = OfficeDrawingRasterRenderer.Render(PdfPageImageRenderer.RenderPage(pdf));
        OfficeColor pixel = raster.GetPixel(24, 94);

        Assert.True(pixel.R < 20 && pixel.G < 20 && pixel.B > 235);
        Assert.DoesNotContain(result.CapabilityDiagnostics, diagnostic => diagnostic.Code == PdfRenderCapabilities.Type3FontSubstitutionId);
    }

    [Theory]
    [InlineData("/S /Transparency /CS /DeviceRGB")]
    [InlineData("/S /Transparency /I false /CS /DeviceRGB")]
    [InlineData("/S /Transparency /I true /K true /CS /DeviceRGB")]
    [InlineData("/S /Transparency /I true")]
    [InlineData("/S /Transparency /I true /CS /DeviceGray")]
    [InlineData("/S /Transparency /I /True /CS /DeviceRGB")]
    public void RenderPage_FailsClosedForUnsupportedType3TransparencyGroupSemantics(string groupEntries) {
        string type3Font = "5 0 obj\n<< /Type /Font /Subtype /Type3 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 6 0 R >> /Encoding << /Differences [65 /A] >> /FirstChar 65 /LastChar 65 /Widths [500] /Resources << /XObject << /Fm1 7 0 R >> >> >>\nendobj";
        string glyphA = BuildStreamObject(6, "<<", "500 0 d0 /Fm1 Do");
        string form = BuildStreamObject(7, "<< /Type /XObject /Subtype /Form /BBox [0 0 500 700] /Group << " + groupEntries + " >> /Resources << >>", "0 0 500 700 re f");
        byte[] pdf = BuildSingleStreamPdf("BT /FType3 18 Tf 20 100 Td (A) Tj ET", "<< /Font << /FType3 5 0 R >> >>", type3Font, glyphA, form);

        AssertType3FallsBackWithoutNativeShapes(pdf);
    }

    [Fact]
    public void RenderPage_ProjectsTransparencyGroupInsideUncoloredType3Glyph() {
        string type3Font = "5 0 obj\n<< /Type /Font /Subtype /Type3 /PaintType 2 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 6 0 R >> /Encoding << /Differences [65 /A] >> /FirstChar 65 /LastChar 65 /Widths [500] /Resources << /XObject << /Fm1 7 0 R >> >> >>\nendobj";
        string glyphA = BuildStreamObject(6, "<<", "500 0 d0 /Fm1 Do");
        string form = BuildStreamObject(7, "<< /Type /XObject /Subtype /Form /BBox [0 0 500 700] /Group << /Type /Group /S /Transparency /I true /CS /DeviceRGB >> /Resources << >>", "0 0 500 700 re f");
        byte[] pdf = BuildSingleStreamPdf("0 0 1 rg BT /FType3 18 Tf 20 100 Td (A) Tj ET", "<< /Font << /FType3 5 0 R >> >>", type3Font, glyphA, form);

        PdfPageRenderResult result = Assert.Single(PdfPageImageRenderer.RenderPages(pdf));
        OfficeRasterImage raster = OfficeDrawingRasterRenderer.Render(PdfPageImageRenderer.RenderPage(pdf));

        Assert.DoesNotContain(result.CapabilityDiagnostics, diagnostic => diagnostic.Code == PdfRenderCapabilities.Type3FontSubstitutionId);
        OfficeColor pixel = raster.GetPixel(24, 94);
        Assert.True(pixel.R < 20 && pixel.G < 20 && pixel.B > 235);
    }

    [Fact]
    public void RenderPage_FailsClosedForMalformedFormStreamInsideType3GlyphProgram() {
        string type3Font = "5 0 obj\n<< /Type /Font /Subtype /Type3 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 6 0 R >> /Encoding << /Differences [65 /A] >> /FirstChar 65 /LastChar 65 /Widths [500] /Resources << /XObject << /Fm1 7 0 R >> >> >>\nendobj";
        string glyphA = BuildStreamObject(6, "<<", "500 0 d0 /Fm1 Do");
        string form = BuildStreamObject(7, "<< /Type /XObject /Subtype /Form /BBox [0 0 500 700] /Filter /FlateDecode /Resources << >>", "not-valid-flate-data");
        byte[] pdf = BuildSingleStreamPdf("BT /FType3 18 Tf 20 100 Td (A) Tj ET", "<< /Font << /FType3 5 0 R >> >>", type3Font, glyphA, form);

        AssertType3FallsBackWithoutNativeShapes(pdf);
    }

    [Fact]
    public void RenderPage_PreservesDecodedStreamLimitForFormInsideType3GlyphProgram() {
        string type3Font = "5 0 obj\n<< /Type /Font /Subtype /Type3 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 6 0 R >> /Encoding << /Differences [65 /A] >> /FirstChar 65 /LastChar 65 /Widths [500] /Resources << /XObject << /Fm1 7 0 R >> >> >>\nendobj";
        string glyphA = BuildStreamObject(6, "<<", "500 0 d0 /Fm1 Do");
        string form = BuildStreamObject(7, "<< /Type /XObject /Subtype /Form /BBox [0 0 500 700] /Resources << >>", new string(' ', 128) + "0 0 500 700 re f");
        byte[] pdf = BuildSingleStreamPdf("BT /FType3 18 Tf 20 100 Td (A) Tj ET", "<< /Font << /FType3 5 0 R >> >>", type3Font, glyphA, form);
        PdfReadDocument document = PdfReadDocument.Open(pdf, new PdfLoadOptions {
            Limits = new PdfReadLimits { MaxDecodedStreamBytes = 64 }
        });

        OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() => document.Pages[0].ToDrawing());

        Assert.Equal(nameof(PdfReadLimits.MaxDecodedStreamBytes), exception.LimitName);
        Assert.Equal(64, exception.Limit);
    }

    [Fact]
    public void RenderPage_ProjectsType3GlyphProgramInsidePageFormWithoutSubstitution() {
        string form = BuildStreamObject(5, "<< /Type /XObject /Subtype /Form /BBox [0 0 240 200] /Resources << /Font << /FType3 6 0 R >> >>", "BT /FType3 18 Tf 20 100 Td (A) Tj ET");
        string type3Font = "6 0 obj\n<< /Type /Font /Subtype /Type3 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 7 0 R >> /Encoding << /Differences [65 /A] >> /FirstChar 65 /LastChar 65 /Widths [500] /Resources << >> >>\nendobj";
        string glyphA = BuildStreamObject(7, "<<", "500 0 d0 0 0 500 700 re f");
        byte[] pdf = BuildSingleStreamPdf("/Fm1 Do", "<< /XObject << /Fm1 5 0 R >> >>", form, type3Font, glyphA);

        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);
        OfficeRasterImage raster = OfficeDrawingRasterRenderer.Render(drawing);

        Assert.Empty(drawing.Elements.OfType<OfficeDrawingText>());
        Assert.Equal(OfficeColor.Black, raster.GetPixel(24, 94));
    }

    [Fact]
    public void RenderPage_KeepsType3GlyphBatchBeforeFollowingFormPaintOperator() {
        string glyphs = new string('A', 128);
        string form = BuildStreamObject(5, "<< /Type /XObject /Subtype /Form /BBox [0 0 240 200] /Resources << /Font << /FType3 6 0 R >> >>", "BT /FType3 18 Tf 20 100 Td (" + glyphs + ") Tj ET 1 0 0 rg 20 100 9 13 re f");
        string type3Font = "6 0 obj\n<< /Type /Font /Subtype /Type3 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 7 0 R >> /Encoding << /Differences [65 /A] >> /FirstChar 65 /LastChar 65 /Widths [0] /Resources << >> >>\nendobj";
        string glyphA = BuildStreamObject(7, "<<", "0 0 d0 0 0 500 700 re f");
        byte[] pdf = BuildSingleStreamPdf("/Fm1 Do", "<< /XObject << /Fm1 5 0 R >> >>", form, type3Font, glyphA);

        OfficeRasterImage raster = OfficeDrawingRasterRenderer.Render(PdfPageImageRenderer.RenderPage(pdf));

        Assert.Equal(OfficeColor.Red, raster.GetPixel(24, 94));
    }

    [Fact]
    public void RenderPage_BoundsType3GlyphProgramInvocations() {
        string type3Font = "5 0 obj\n<< /Type /Font /Subtype /Type3 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 6 0 R >> /Encoding << /Differences [65 /A] >> /FirstChar 65 /LastChar 65 /Widths [500] /Resources << >> >>\nendobj";
        string glyphA = BuildStreamObject(6, "<<", "500 0 d0 0 0 500 700 re f");
        byte[] pdf = BuildSingleStreamPdf("BT /FType3 18 Tf 20 100 Td (AA) Tj ET", "<< /Font << /FType3 5 0 R >> >>", type3Font, glyphA);
        PdfReadDocument document = PdfReadDocument.Open(pdf, new PdfLoadOptions {
            Limits = new PdfReadLimits { MaxType3GlyphInvocationsPerPage = 1 }
        });

        OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() => document.Pages[0].ToDrawing());

        Assert.Equal(nameof(PdfReadLimits.MaxType3GlyphInvocationsPerPage), exception.LimitName);
        Assert.Equal(1, exception.Limit);
        Assert.Equal(2, exception.Actual);
    }

    [Fact]
    public void RenderPage_DecodesFilteredType3GlyphProgramAndHonorsPageClip() {
        string type3Font = "5 0 obj\n<< /Type /Font /Subtype /Type3 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 6 0 R >> /Encoding << /Differences [65 /A] >> /FirstChar 65 /LastChar 65 /Widths [500] /Resources << >> >>\nendobj";
        string glyphProgram = "500 0 d0 0 0 500 700 re f";
        string encodedGlyph = BitConverter.ToString(Encoding.ASCII.GetBytes(glyphProgram)).Replace("-", string.Empty) + ">";
        string glyphA = BuildStreamObject(6, "<< /Filter /ASCIIHexDecode", encodedGlyph);
        byte[] pdf = BuildSingleStreamPdf("20 100 5 7 re W n BT /FType3 18 Tf 20 100 Td (A) Tj ET", "<< /Font << /FType3 5 0 R >> >>", type3Font, glyphA);

        OfficeRasterImage raster = OfficeDrawingRasterRenderer.Render(PdfPageImageRenderer.RenderPage(pdf));

        Assert.Equal(OfficeColor.Black, raster.GetPixel(22, 94));
        Assert.Equal(OfficeColor.Transparent, raster.GetPixel(27, 94));
    }

    [Fact]
    public void RenderPage_FailsClosedForRecursiveType3GlyphProgram() {
        string type3Font = "5 0 obj\n<< /Type /Font /Subtype /Type3 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 6 0 R >> /Encoding << /Differences [65 /A] >> /FirstChar 65 /LastChar 65 /Widths [500] /Resources << /Font << /FType3 5 0 R >> >> >>\nendobj";
        string glyphA = BuildStreamObject(6, "<<", "500 0 d0 BT /FType3 500 Tf (A) Tj ET");
        byte[] pdf = BuildSingleStreamPdf("BT /FType3 18 Tf 20 100 Td (A) Tj ET", "<< /Font << /FType3 5 0 R >> >>", type3Font, glyphA);

        PdfPageRenderResult result = Assert.Single(PdfPageImageRenderer.RenderPages(pdf));
        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);

        Assert.Contains(result.CapabilityDiagnostics, diagnostic => diagnostic.Code == PdfRenderCapabilities.Type3FontSubstitutionId && diagnostic.Subject == "FType3");
        Assert.Single(drawing.Elements.OfType<OfficeDrawingText>());
        Assert.DoesNotContain(drawing.Elements, element => element is OfficeDrawingShape);
    }

    [Fact]
    public void RenderPage_FailsClosedForRecursiveFormInsideType3GlyphProgram() {
        string type3Font = "5 0 obj\n<< /Type /Font /Subtype /Type3 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 6 0 R >> /Encoding << /Differences [65 /A] >> /FirstChar 65 /LastChar 65 /Widths [500] /Resources << /XObject << /Fm1 7 0 R >> >> >>\nendobj";
        string glyphA = BuildStreamObject(6, "<<", "500 0 d0 /Fm1 Do");
        string recursiveForm = BuildStreamObject(7, "<< /Type /XObject /Subtype /Form /BBox [0 0 500 700] /Resources << /XObject << /Fm1 7 0 R >> >>", "0 0 500 700 re f /Fm1 Do");
        byte[] pdf = BuildSingleStreamPdf("BT /FType3 18 Tf 20 100 Td (A) Tj ET", "<< /Font << /FType3 5 0 R >> >>", type3Font, glyphA, recursiveForm);

        AssertType3FallsBackWithoutNativeShapes(pdf);
    }

    [Fact]
    public void RenderPage_ProjectsType3RasterImageGlyphProgram() {
        string type3Font = "5 0 obj\n<< /Type /Font /Subtype /Type3 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 6 0 R >> /Encoding << /Differences [65 /A] >> /FirstChar 65 /LastChar 65 /Widths [500] /Resources << /XObject << /Im1 7 0 R >> >> >>\nendobj";
        string glyphA = BuildStreamObject(6, "<<", "500 0 d0 q 500 0 0 700 0 0 cm /Im1 Do Q");
        string image = BuildStreamObject(7, "<< /Type /XObject /Subtype /Image /Width 1 /Height 1 /ColorSpace /DeviceGray /BitsPerComponent 8", "x");
        byte[] pdf = BuildSingleStreamPdf("BT /FType3 18 Tf 20 100 Td (A) Tj ET", "<< /Font << /FType3 5 0 R >> >>", type3Font, glyphA, image);

        PdfPageRenderResult result = Assert.Single(PdfPageImageRenderer.RenderPages(pdf));
        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);
        OfficeRasterImage raster = OfficeDrawingRasterRenderer.Render(drawing);

        Assert.DoesNotContain(result.CapabilityDiagnostics, diagnostic => diagnostic.Code == PdfRenderCapabilities.Type3FontSubstitutionId);
        Assert.Empty(drawing.Elements.OfType<OfficeDrawingText>());
        Assert.Single(drawing.Images);
        Assert.Equal(OfficeColor.FromRgb(120, 120, 120), raster.GetPixel(24, 94));
    }

    [Fact]
    public void RenderPage_ProjectsInlineImageInsideType3GlyphProgram() {
        string type3Font = "5 0 obj\n<< /Type /Font /Subtype /Type3 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 6 0 R >> /Encoding << /Differences [65 /A] >> /FirstChar 65 /LastChar 65 /Widths [500] /Resources << >> >>\nendobj";
        string glyphA = BuildStreamObject(6, "<<", "500 0 d0 q 500 0 0 700 0 0 cm BI /W 1 /H 1 /CS /G /BPC 8 ID x EI Q");
        byte[] pdf = BuildSingleStreamPdf("BT /FType3 18 Tf 20 100 Td (A) Tj ET", "<< /Font << /FType3 5 0 R >> >>", type3Font, glyphA);

        AssertType3RendersOneNativeImage(pdf);
    }

    [Fact]
    public void RenderPage_DoesNotConsumeDeferredFillPatternForOrdinaryInlineImage() {
        string type3Font = "5 0 obj\n<< /Type /Font /Subtype /Type3 /PaintType 1 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 6 0 R >> /Encoding << /Differences [65 /A] >> /FirstChar 65 /LastChar 65 /Widths [500] /Resources << >> >>\nendobj";
        string glyphA = BuildStreamObject(6, "<<", "500 0 d0 /Pattern cs /Missing scn q 500 0 0 700 0 0 cm BI /W 1 /H 1 /CS /G /BPC 8 ID x EI Q 0 0 1 rg 0 0 500 700 re f");
        byte[] pdf = BuildSingleStreamPdf("BT /FType3 18 Tf 20 100 Td (A) Tj ET", "<< /Font << /FType3 5 0 R >> >>", type3Font, glyphA);

        PdfPageRenderResult result = Assert.Single(PdfPageImageRenderer.RenderPages(pdf));

        Assert.DoesNotContain(result.CapabilityDiagnostics, diagnostic => diagnostic.Code == PdfRenderCapabilities.Type3FontSubstitutionId);
    }

    [Fact]
    public void RenderPage_ReusesType3RasterResourceAcrossRepeatedGlyphs() {
        string type3Font = "5 0 obj\n<< /Type /Font /Subtype /Type3 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 6 0 R >> /Encoding << /Differences [65 /A] >> /FirstChar 65 /LastChar 65 /Widths [500] /Resources << /XObject << /Im1 7 0 R >> >> >>\nendobj";
        string glyphA = BuildStreamObject(6, "<<", "500 0 d0 q 500 0 0 700 0 0 cm /Im1 Do Q");
        string image = BuildStreamObject(7, "<< /Type /XObject /Subtype /Image /Width 1 /Height 1 /ColorSpace /DeviceGray /BitsPerComponent 8", "x");
        byte[] pdf = BuildSingleStreamPdf("BT /FType3 18 Tf 20 100 Td (AA) Tj ET", "<< /Font << /FType3 5 0 R >> >>", type3Font, glyphA, image);

        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);

        Assert.Empty(drawing.Elements.OfType<OfficeDrawingText>());
        Assert.Equal(2, drawing.Images.Count);
    }

    [Fact]
    public void RenderPage_ProjectsImageInsideFormNestedInType3GlyphProgram() {
        string type3Font = "5 0 obj\n<< /Type /Font /Subtype /Type3 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 6 0 R >> /Encoding << /Differences [65 /A] >> /FirstChar 65 /LastChar 65 /Widths [500] /Resources << /XObject << /Fm1 7 0 R >> >> >>\nendobj";
        string glyphA = BuildStreamObject(6, "<<", "500 0 d0 /Fm1 Do");
        string form = BuildStreamObject(7, "<< /Type /XObject /Subtype /Form /BBox [0 0 500 700] /Resources << /XObject << /Im1 8 0 R >> >>", "q 500 0 0 700 0 0 cm /Im1 Do Q");
        string image = BuildStreamObject(8, "<< /Type /XObject /Subtype /Image /Width 1 /Height 1 /ColorSpace /DeviceGray /BitsPerComponent 8", "x");
        byte[] pdf = BuildSingleStreamPdf("BT /FType3 18 Tf 20 100 Td (A) Tj ET", "<< /Font << /FType3 5 0 R >> >>", type3Font, glyphA, form, image);

        AssertType3RendersOneNativeImage(pdf);
    }

    [Fact]
    public void RenderPage_PreservesMixedVectorImageOrderInsideType3Form() {
        string type3Font = "5 0 obj\n<< /Type /Font /Subtype /Type3 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 6 0 R >> /Encoding << /Differences [65 /A] >> /FirstChar 65 /LastChar 65 /Widths [500] /Resources << /XObject << /Fm1 7 0 R >> >> >>\nendobj";
        string glyphA = BuildStreamObject(6, "<<", "500 0 d0 /Fm1 Do");
        string form = BuildStreamObject(7, "<< /Type /XObject /Subtype /Form /BBox [0 0 500 700] /Resources << /XObject << /Im1 8 0 R >> >>", "1 0 0 rg 0 0 500 700 re f q 250 0 0 700 0 0 cm /Im1 Do Q 0 0 1 rg 250 0 250 700 re f");
        string image = BuildStreamObject(8, "<< /Type /XObject /Subtype /Image /Width 1 /Height 1 /ColorSpace /DeviceGray /BitsPerComponent 8", "x");
        byte[] pdf = BuildSingleStreamPdf("BT /FType3 18 Tf 20 100 Td (A) Tj ET", "<< /Font << /FType3 5 0 R >> >>", type3Font, glyphA, form, image);

        OfficeRasterImage raster = OfficeDrawingRasterRenderer.Render(PdfPageImageRenderer.RenderPage(pdf));

        Assert.Equal(OfficeColor.FromRgb(120, 120, 120), raster.GetPixel(22, 94));
        Assert.Equal(OfficeColor.Blue, raster.GetPixel(27, 94));
    }

    [Fact]
    public void RenderPage_PreservesMixedOrderAcrossDeeplyNestedType3Forms() {
        string type3Font = "5 0 obj\n<< /Type /Font /Subtype /Type3 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 6 0 R >> /Encoding << /Differences [65 /A] >> /FirstChar 65 /LastChar 65 /Widths [500] /Resources << /XObject << /Fm1 7 0 R >> >> >>\nendobj";
        string glyphA = BuildStreamObject(6, "<<", "500 0 d0 /Fm1 Do");
        string outerForm = BuildStreamObject(7, "<< /Type /XObject /Subtype /Form /BBox [0 0 500 700] /Resources << /XObject << /Fm2 8 0 R >> >>", "/Fm2 Do");
        string innerForm = BuildStreamObject(8, "<< /Type /XObject /Subtype /Form /BBox [0 0 500 700] /Resources << /XObject << /Im1 9 0 R >> >>", "1 0 0 rg 0 0 500 700 re f q 250 0 0 700 0 0 cm /Im1 Do Q 0 0 1 rg 250 0 250 700 re f");
        string image = BuildStreamObject(9, "<< /Type /XObject /Subtype /Image /Width 1 /Height 1 /ColorSpace /DeviceGray /BitsPerComponent 8", "x");
        byte[] pdf = BuildSingleStreamPdf("BT /FType3 18 Tf 20 100 Td (A) Tj ET", "<< /Font << /FType3 5 0 R >> >>", type3Font, glyphA, outerForm, innerForm, image);

        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);
        OfficeRasterImage raster = OfficeDrawingRasterRenderer.Render(drawing);

        Assert.Empty(drawing.Elements.OfType<OfficeDrawingText>());
        Assert.Equal(OfficeColor.FromRgb(120, 120, 120), raster.GetPixel(22, 94));
        Assert.Equal(OfficeColor.Blue, raster.GetPixel(27, 94));
    }

    [Fact]
    public void RenderPage_UsesOuterColorForType3ImageMaskGlyphProgram() {
        string type3Font = "5 0 obj\n<< /Type /Font /Subtype /Type3 /PaintType 2 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 6 0 R >> /Encoding << /Differences [65 /A] >> /FirstChar 65 /LastChar 65 /Widths [500] /Resources << /XObject << /Im1 7 0 R >> >> >>\nendobj";
        string glyphA = BuildStreamObject(6, "<<", "500 0 d0 1 0 0 rg q 500 0 0 700 0 0 cm /Im1 Do Q");
        string imageMask = BuildStreamObject(7, "<< /Type /XObject /Subtype /Image /Width 1 /Height 1 /ImageMask true /BitsPerComponent 1 /Decode [0 1]", "x");
        byte[] pdf = BuildSingleStreamPdf("0 0 1 rg BT /FType3 18 Tf 20 100 Td (A) Tj ET", "<< /Font << /FType3 5 0 R >> >>", type3Font, glyphA, imageMask);

        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);
        OfficeRasterImage raster = OfficeDrawingRasterRenderer.Render(drawing);

        Assert.Empty(drawing.Elements.OfType<OfficeDrawingText>());
        Assert.Single(drawing.Images);
        Assert.Equal(OfficeColor.Blue, raster.GetPixel(24, 94));
    }

    [Fact]
    public void RenderPage_FailsClosedForIntrinsicColorImageInUncoloredType3Glyph() {
        string type3Font = "5 0 obj\n<< /Type /Font /Subtype /Type3 /PaintType 2 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 6 0 R >> /Encoding << /Differences [65 /A] >> /FirstChar 65 /LastChar 65 /Widths [500] /Resources << /XObject << /Im1 7 0 R >> >> >>\nendobj";
        string glyphA = BuildStreamObject(6, "<<", "500 0 d0 q 500 0 0 700 0 0 cm /Im1 Do Q");
        string image = BuildStreamObject(7, "<< /Type /XObject /Subtype /Image /Width 1 /Height 1 /ColorSpace /DeviceGray /BitsPerComponent 8", "x");
        byte[] pdf = BuildSingleStreamPdf("0 0 1 rg BT /FType3 18 Tf 20 100 Td (A) Tj ET", "<< /Font << /FType3 5 0 R >> >>", type3Font, glyphA, image);

        AssertType3FallsBackWithoutNativeShapes(pdf);
        Assert.Empty(PdfPageImageRenderer.RenderPage(pdf).Images);
    }

    [Fact]
    public void RenderPages_FailsClosedForIccApproximationInsideType3RasterGlyph() {
        string type3Font = "5 0 obj\n<< /Type /Font /Subtype /Type3 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 6 0 R >> /Encoding << /Differences [65 /A] >> /FirstChar 65 /LastChar 65 /Widths [500] /Resources << /XObject << /Im1 7 0 R >> >> >>\nendobj";
        string glyphA = BuildStreamObject(6, "<<", "500 0 d0 q 500 0 0 700 0 0 cm /Im1 Do Q");
        string image = BuildStreamObject(7, "<< /Type /XObject /Subtype /Image /Width 1 /Height 1 /ColorSpace [/ICCBased 8 0 R] /BitsPerComponent 8", "abc");
        string profile = "8 0 obj\n<< /N 3 /Alternate /DeviceRGB /Length 0 >>\nstream\n\nendstream\nendobj";
        byte[] pdf = BuildSingleStreamPdf("BT /FType3 18 Tf 20 100 Td (A) Tj ET", "<< /Font << /FType3 5 0 R >> >>", type3Font, glyphA, image, profile);

        PdfPageRenderResult result = Assert.Single(PdfPageImageRenderer.RenderPages(pdf));

        Assert.Contains(result.CapabilityDiagnostics, diagnostic => diagnostic.Code == PdfRenderCapabilities.IccColorSpaceId && diagnostic.Subject == "Im1");
        Assert.Contains(result.CapabilityDiagnostics, diagnostic => diagnostic.Code == PdfRenderCapabilities.Type3FontSubstitutionId);
    }

    [Fact]
    public void RenderPage_ProjectsSupportedSeparationColorSpaceInsideType3RasterGlyph() {
        string type3Font = "5 0 obj\n<< /Type /Font /Subtype /Type3 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 6 0 R >> /Encoding << /Differences [65 /A] >> /FirstChar 65 /LastChar 65 /Widths [500] /Resources << /ColorSpace << /CsSpot [/Separation /Spot /DeviceRGB 8 0 R] >> /XObject << /Im1 7 0 R >> >> >>\nendobj";
        string glyphA = BuildStreamObject(6, "<<", "500 0 d0 q 500 0 0 700 0 0 cm /Im1 Do Q");
        string image = BuildStreamObject(7, "<< /Type /XObject /Subtype /Image /Width 1 /Height 1 /ColorSpace /CsSpot /BitsPerComponent 8", "x");
        string function = "8 0 obj\n<< /FunctionType 2 /Domain [0 1] /C0 [0 0 0] /C1 [1 0 0] /N 1 >>\nendobj";
        byte[] pdf = BuildSingleStreamPdf("BT /FType3 18 Tf 20 100 Td (A) Tj ET", "<< /Font << /FType3 5 0 R >> >>", type3Font, glyphA, image, function);

        AssertType3RendersOneNativeImage(pdf);
    }

    [Fact]
    public void RenderPage_ProjectsNestedUncoloredVectorType3WithoutSubstitutionDiagnostic() {
        string outerFont = "5 0 obj\n<< /Type /Font /Subtype /Type3 /PaintType 2 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 6 0 R >> /Encoding << /Differences [65 /A] >> /FirstChar 65 /LastChar 65 /Widths [500] /Resources << /Font << /Nested 7 0 R >> >> >>\nendobj";
        string outerGlyph = BuildStreamObject(6, "<<", "500 0 d0 BT /Nested 500 Tf (B) Tj ET");
        string nestedFont = "7 0 obj\n<< /Type /Font /Subtype /Type3 /PaintType 2 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /B 8 0 R >> /Encoding << /Differences [66 /B] >> /FirstChar 66 /LastChar 66 /Widths [500] /Resources << >> >>\nendobj";
        string nestedGlyph = BuildStreamObject(8, "<<", "500 0 d0 0 0 500 700 re f");
        byte[] pdf = BuildSingleStreamPdf("0 0 1 rg BT /FType3 18 Tf 20 100 Td (A) Tj ET", "<< /Font << /FType3 5 0 R >> >>", outerFont, outerGlyph, nestedFont, nestedGlyph);

        PdfPageRenderResult result = Assert.Single(PdfPageImageRenderer.RenderPages(pdf));
        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);

        Assert.DoesNotContain(result.CapabilityDiagnostics, diagnostic => diagnostic.Code == PdfRenderCapabilities.Type3FontSubstitutionId);
        Assert.Empty(drawing.Elements.OfType<OfficeDrawingText>());
        Assert.Equal(OfficeColor.Blue, OfficeDrawingRasterRenderer.Render(drawing).GetPixel(23, 95));
    }

    [Fact]
    public void RenderPage_FallsBackForNestedColoredType3InsideUncoloredGlyph() {
        string outerFont = "5 0 obj\n<< /Type /Font /Subtype /Type3 /PaintType 2 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 6 0 R >> /Encoding << /Differences [65 /A] >> /FirstChar 65 /LastChar 65 /Widths [500] /Resources << /Font << /Nested 7 0 R >> >> >>\nendobj";
        string outerGlyph = BuildStreamObject(6, "<<", "500 0 d0 BT /Nested 500 Tf (B) Tj ET");
        string nestedFont = "7 0 obj\n<< /Type /Font /Subtype /Type3 /PaintType 1 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /B 8 0 R >> /Encoding << /Differences [66 /B] >> /FirstChar 66 /LastChar 66 /Widths [500] /Resources << >> >>\nendobj";
        string nestedGlyph = BuildStreamObject(8, "<<", "500 0 d0 1 0 0 rg 0 0 500 700 re f");
        byte[] pdf = BuildSingleStreamPdf("0 0 1 rg BT /FType3 18 Tf 20 100 Td (A) Tj ET", "<< /Font << /FType3 5 0 R >> >>", outerFont, outerGlyph, nestedFont, nestedGlyph);

        PdfPageRenderResult result = Assert.Single(PdfPageImageRenderer.RenderPages(pdf));

        Assert.Contains(result.CapabilityDiagnostics, diagnostic => diagnostic.Code == PdfRenderCapabilities.Type3FontSubstitutionId);
        AssertType3FallsBackWithoutNativeShapes(pdf);
    }

    [Fact]
    public void RenderPage_DoesNotSuppressPageTextAtNestedType3LocalPaintOrder() {
        string pageContent = "BT /FType3 18 Tf 20 100 Td (A) Tj ET\nBT /F1 18 Tf 50 100 Td (X) Tj ET";
        int ordinaryTextPaintOrder = pageContent.LastIndexOf("Tj", StringComparison.Ordinal);
        string nestedPrefix = "500 0 d0 BT /Nested 500 Tf (B) ";
        string nestedInvocation = nestedPrefix + new string(' ', Math.Max(0, ordinaryTextPaintOrder - nestedPrefix.Length)) + "Tj ET";
        string type3Font = "5 0 obj\n<< /Type /Font /Subtype /Type3 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 6 0 R >> /Encoding << /Differences [65 /A] >> /FirstChar 65 /LastChar 65 /Widths [500] /Resources << /Font << /Nested 7 0 R >> >> >>\nendobj";
        string glyphA = BuildStreamObject(6, "<<", nestedInvocation);
        string nestedFont = "7 0 obj\n<< /Type /Font /Subtype /Type3 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /B 8 0 R >> /Encoding << /Differences [66 /B] >> /FirstChar 66 /LastChar 66 /Widths [500] /Resources << >> >>\nendobj";
        string glyphB = BuildStreamObject(8, "<<", "500 0 d0 0 0 500 700 re f");
        string ordinaryFont = "9 0 obj\n<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>\nendobj";
        byte[] pdf = BuildSingleStreamPdf(pageContent, "<< /Font << /FType3 5 0 R /F1 9 0 R >> >>", type3Font, glyphA, nestedFont, glyphB, ordinaryFont);

        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);

        Assert.Contains(drawing.Elements.OfType<OfficeDrawingText>(), text => text.Text == "X");
    }

    [Fact]
    public void RenderPage_ProjectsNestedImageMaskInsideUncoloredType3Glyph() {
        string outerFont = "5 0 obj\n<< /Type /Font /Subtype /Type3 /PaintType 2 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 6 0 R >> /Encoding << /Differences [65 /A] >> /FirstChar 65 /LastChar 65 /Widths [500] /Resources << /Font << /Nested 7 0 R >> >> >>\nendobj";
        string outerGlyph = BuildStreamObject(6, "<<", "500 0 d0 BT /Nested 500 Tf (B) Tj ET");
        string nestedFont = "7 0 obj\n<< /Type /Font /Subtype /Type3 /PaintType 2 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /B 8 0 R >> /Encoding << /Differences [66 /B] >> /FirstChar 66 /LastChar 66 /Widths [500] /Resources << /XObject << /Im1 9 0 R >> >> >>\nendobj";
        string nestedGlyph = BuildStreamObject(8, "<<", "500 0 d0 q 500 0 0 700 0 0 cm /Im1 Do Q");
        string imageMask = BuildStreamObject(9, "<< /Type /XObject /Subtype /Image /Width 1 /Height 1 /ImageMask true /BitsPerComponent 1 /Decode [0 1]", "x");
        byte[] pdf = BuildSingleStreamPdf("0 0 1 rg BT /FType3 18 Tf 20 100 Td (A) Tj ET", "<< /Font << /FType3 5 0 R >> >>", outerFont, outerGlyph, nestedFont, nestedGlyph, imageMask);

        PdfPageRenderResult result = Assert.Single(PdfPageImageRenderer.RenderPages(pdf));
        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);

        Assert.DoesNotContain(result.CapabilityDiagnostics, diagnostic => diagnostic.Code == PdfRenderCapabilities.Type3FontSubstitutionId);
        Assert.Empty(drawing.Elements.OfType<OfficeDrawingText>());
        Assert.Single(drawing.Images);
        Assert.Equal(OfficeColor.Blue, OfficeDrawingRasterRenderer.Render(drawing).GetPixel(24, 94));
    }

    [Fact]
    public void RenderPages_Type3Jpeg2000DecodesWithoutCallerCodecAndRetainsGlyphImage() {
        string type3Font = "5 0 obj\n<< /Type /Font /Subtype /Type3 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 6 0 R >> /Encoding << /Differences [65 /A] >> /FirstChar 65 /LastChar 65 /Widths [500] /Resources << /XObject << /Im1 7 0 R >> >> >>\nendobj";
        string glyphA = BuildStreamObject(6, "<<", "500 0 d0 q 500 0 0 700 0 0 cm /Im1 Do Q");
        byte[] payload = ReadScanJpx("rgb");
        string image = BuildStreamObject(7, "<< /Type /XObject /Subtype /Image /Width 1 /Height 1 /ColorSpace /DeviceRGB /BitsPerComponent 8 /Filter [/ASCIIHexDecode /JPXDecode]", BitConverter.ToString(payload).Replace("-", "") + ">");
        byte[] pdf = BuildSingleStreamPdf("BT /FType3 18 Tf 20 100 Td (A) Tj ET", "<< /Font << /FType3 5 0 R >> >>", type3Font, glyphA, image);
        var codec = new ScanJpxCodec(payload);
        PdfPageRenderResult decoded = Assert.Single(PdfPageImageRenderer.RenderPages(pdf,
            options: new PdfImageExportOptions { ImageCodec = codec, ContinueOnError = false }));
        Assert.True(decoded.Succeeded);
        Assert.Equal(0, codec.Calls);
        Assert.DoesNotContain(decoded.CapabilityDiagnostics, diagnostic => diagnostic.Code == PdfRenderCapabilities.Type3FontSubstitutionId);
    }

    [Fact]
    public void RenderPage_FailsClosedForMalformedType3RasterImageGlyphProgram() {
        string type3Font = "5 0 obj\n<< /Type /Font /Subtype /Type3 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 6 0 R >> /Encoding << /Differences [65 /A] >> /FirstChar 65 /LastChar 65 /Widths [500] /Resources << /XObject << /Im1 7 0 R >> >> >>\nendobj";
        string glyphA = BuildStreamObject(6, "<<", "500 0 d0 q 500 0 0 700 0 0 cm /Im1 Do Q");
        string malformedImage = BuildStreamObject(7, "<< /Type /XObject /Subtype /Image /Width 2 /Height 2 /ColorSpace /DeviceRGB /BitsPerComponent 8", "x");
        byte[] pdf = BuildSingleStreamPdf("BT /FType3 18 Tf 20 100 Td (A) Tj ET", "<< /Font << /FType3 5 0 R >> >>", type3Font, glyphA, malformedImage);

        AssertType3FallsBackWithoutNativeShapes(pdf);
        Assert.Empty(PdfPageImageRenderer.RenderPage(pdf).Images);
    }

    [Fact]
    public void RenderPage_DoesNotPublishType3ImagesWhenLaterGlyphFails() {
        string type3Font = "5 0 obj\n<< /Type /Font /Subtype /Type3 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 6 0 R >> /Encoding << /Differences [65 /A /B] >> /FirstChar 65 /LastChar 66 /Widths [500 500] /Resources << /XObject << /Im1 7 0 R >> >> >>\nendobj";
        string glyphA = BuildStreamObject(6, "<<", "500 0 d0 q 500 0 0 700 0 0 cm /Im1 Do Q");
        string image = BuildStreamObject(7, "<< /Type /XObject /Subtype /Image /Width 1 /Height 1 /ColorSpace /DeviceGray /BitsPerComponent 8", "x");
        byte[] pdf = BuildSingleStreamPdf("BT /FType3 18 Tf 20 100 Td (AB) Tj ET", "<< /Font << /FType3 5 0 R >> >>", type3Font, glyphA, image);

        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);

        Assert.Single(drawing.Elements.OfType<OfficeDrawingText>());
        Assert.Empty(drawing.Images);
    }

    [Fact]
    public void RenderPage_ProjectsType3RasterGlyphInsideAnnotationAppearance() {
        string annotation = "5 0 obj\n<< /Type /Annot /Subtype /Stamp /Rect [20 20 80 80] /AP << /N 6 0 R >> >>\nendobj";
        string appearance = BuildStreamObject(6, "<< /Type /XObject /Subtype /Form /BBox [0 0 60 60] /Resources << /Font << /FType3 7 0 R >> >>", "BT /FType3 18 Tf 0 40 Td (A) Tj ET");
        string type3Font = "7 0 obj\n<< /Type /Font /Subtype /Type3 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 8 0 R >> /Encoding << /Differences [65 /A] >> /FirstChar 65 /LastChar 65 /Widths [500] /Resources << /XObject << /Im1 9 0 R >> >> >>\nendobj";
        string glyphA = BuildStreamObject(8, "<<", "500 0 d0 q 500 0 0 700 0 0 cm /Im1 Do Q");
        string image = BuildStreamObject(9, "<< /Type /XObject /Subtype /Image /Width 1 /Height 1 /ColorSpace /DeviceGray /BitsPerComponent 8", "x");
        byte[] pdf = BuildSingleStreamPdfWithPageEntries("", "<< >>", "/Annots [5 0 R]", annotation, appearance, type3Font, glyphA, image);

        PdfPageRenderResult result = Assert.Single(PdfPageImageRenderer.RenderPages(pdf));
        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);

        Assert.DoesNotContain(result.CapabilityDiagnostics, diagnostic => diagnostic.Code == PdfRenderCapabilities.Type3FontSubstitutionId);
        Assert.Empty(drawing.Elements.OfType<OfficeDrawingText>());
        Assert.Single(drawing.Images);
    }

    [Fact]
    public void RenderPage_TreatsType3TextArrayAsOneAtomicGlyphBatch() {
        string type3Font = "5 0 obj\n<< /Type /Font /Subtype /Type3 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 6 0 R >> /Encoding << /Differences [65 /A /B] >> /FirstChar 65 /LastChar 66 /Widths [500 500] /Resources << >> >>\nendobj";
        string glyphA = BuildStreamObject(6, "<<", "500 0 d0 0 0 500 700 re f");
        byte[] pdf = BuildSingleStreamPdf("BT /FType3 18 Tf 20 100 Td [(A) 20 (B)] TJ ET", "<< /Font << /FType3 5 0 R >> >>", type3Font, glyphA);

        PdfPageRenderResult result = Assert.Single(PdfPageImageRenderer.RenderPages(pdf));
        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);

        Assert.Contains(result.CapabilityDiagnostics, diagnostic => diagnostic.Code == PdfRenderCapabilities.Type3FontSubstitutionId && diagnostic.Subject == "FType3");
        Assert.Equal(2, drawing.Elements.OfType<OfficeDrawingText>().Count());
        Assert.DoesNotContain(drawing.Elements, element => element is OfficeDrawingShape);
    }

    [Fact]
    public void RenderPage_BoundsWholeType3TextArrayBeforeCreatingGlyphBatch() {
        string type3Font = "5 0 obj\n<< /Type /Font /Subtype /Type3 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 6 0 R >> /Encoding << /Differences [65 /A] >> /FirstChar 65 /LastChar 65 /Widths [500] /Resources << >> >>\nendobj";
        string glyphA = BuildStreamObject(6, "<<", "500 0 d0 0 0 500 700 re f");
        byte[] pdf = BuildSingleStreamPdf("BT /FType3 18 Tf 20 100 Td [(A) 20 (A)] TJ ET", "<< /Font << /FType3 5 0 R >> >>", type3Font, glyphA);
        PdfReadDocument document = PdfReadDocument.Open(pdf, new PdfLoadOptions {
            Limits = new PdfReadLimits { MaxType3GlyphInvocationsPerPage = 1 }
        });

        OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() => document.Pages[0].ToDrawing());

        Assert.Equal(nameof(PdfReadLimits.MaxType3GlyphInvocationsPerPage), exception.LimitName);
        Assert.Equal(2, exception.Actual);
    }

    [Fact]
    public void RenderPage_SkipsType3GlyphProgramInsideHiddenOptionalContent() {
        PdfPageRenderResult result = Assert.Single(PdfPageImageRenderer.RenderPages(BuildHiddenOptionalContentType3Pdf()));
        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(BuildHiddenOptionalContentType3Pdf());

        Assert.DoesNotContain(result.CapabilityDiagnostics, diagnostic => diagnostic.Code == PdfRenderCapabilities.Type3FontSubstitutionId);
        Assert.Empty(drawing.Elements.OfType<OfficeDrawingShape>());
        Assert.Empty(drawing.Elements.OfType<OfficeDrawingText>());
    }

    [Theory]
    [InlineData("/StandardEncoding", 33, "exclam")]
    [InlineData("/WinAnsiEncoding", 128, "Euro")]
    public void RenderPage_ResolvesPredefinedType3EncodingGlyphNames(string encoding, int characterCode, string glyphName) {
        string type3Font = "5 0 obj\n<< /Type /Font /Subtype /Type3 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /" + glyphName + " 6 0 R >> /Encoding " + encoding + " /FirstChar " + characterCode + " /LastChar " + characterCode + " /Widths [500] /Resources << >> >>\nendobj";
        string glyph = BuildStreamObject(6, "<<", "500 0 d0 0 0 500 700 re f");
        string character = "<" + characterCode.ToString("X2", System.Globalization.CultureInfo.InvariantCulture) + ">";
        byte[] pdf = BuildSingleStreamPdf("BT /FType3 18 Tf 20 100 Td " + character + " Tj ET", "<< /Font << /FType3 5 0 R >> >>", type3Font, glyph);

        PdfPageRenderResult result = Assert.Single(PdfPageImageRenderer.RenderPages(pdf));
        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);

        Assert.DoesNotContain(result.CapabilityDiagnostics, diagnostic => diagnostic.Code == PdfRenderCapabilities.Type3FontSubstitutionId);
        Assert.Contains(drawing.Elements, element => element is OfficeDrawingShape);
    }

    [Fact]
    public void RenderPage_FailsClosedWhenType3GlyphProgramPaintsOrdinaryText() {
        string type3Font = "5 0 obj\n<< /Type /Font /Subtype /Type3 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 6 0 R >> /Encoding << /Differences [65 /A] >> /FirstChar 65 /LastChar 65 /Widths [500] /Resources << /Font << /F1 7 0 R >> >> >>\nendobj";
        string glyphA = BuildStreamObject(6, "<<", "500 0 d0 BT /F1 500 Tf (X) Tj ET");
        string ordinaryFont = "7 0 obj\n<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>\nendobj";
        byte[] pdf = BuildSingleStreamPdf("BT /FType3 18 Tf 20 100 Td (A) Tj ET", "<< /Font << /FType3 5 0 R >> >>", type3Font, glyphA, ordinaryFont);

        AssertType3FallsBackWithoutNativeShapes(pdf);
    }

    [Fact]
    public void RenderPage_ProjectsSupportedBlendEffectInsideType3GlyphProgram() {
        string type3Font = "5 0 obj\n<< /Type /Font /Subtype /Type3 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 6 0 R >> /Encoding << /Differences [65 /A] >> /FirstChar 65 /LastChar 65 /Widths [500] /Resources << /ExtGState << /GS1 7 0 R >> >> >>\nendobj";
        string glyphA = BuildStreamObject(6, "<<", "500 0 d0 /GS1 gs 0 0 500 700 re f");
        string graphicsState = "7 0 obj\n<< /Type /ExtGState /BM /Multiply >>\nendobj";
        byte[] pdf = BuildSingleStreamPdf("1 0 0 rg 0 80 100 40 re f 0 0 1 rg BT /FType3 18 Tf 20 100 Td (A) Tj ET", "<< /Font << /FType3 5 0 R >> >>", type3Font, glyphA, graphicsState);

        PdfPageRenderResult result = Assert.Single(PdfPageImageRenderer.RenderPages(pdf));
        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);
        OfficeDrawingEffectGroup effect = Assert.Single(drawing.Elements.OfType<OfficeDrawingEffectGroup>());

        Assert.Equal(OfficeBlendMode.Multiply, effect.BlendMode);
        Assert.Single(effect.Drawing.Elements.OfType<OfficeDrawingShape>());
        Assert.DoesNotContain(result.CapabilityDiagnostics, diagnostic => diagnostic.Code == PdfRenderCapabilities.Type3FontSubstitutionId);
        OfficeColor pixel = OfficeDrawingRasterRenderer.Render(drawing).GetPixel(24, 94);
        Assert.True(pixel.R < 20 && pixel.G < 20 && pixel.B < 20);
    }

    [Theory]
    [InlineData("Alpha", OfficeSoftMaskMode.Alpha, "")]
    [InlineData("Luminosity", OfficeSoftMaskMode.Luminosity, "")]
    [InlineData("Alpha", OfficeSoftMaskMode.Alpha, "/TR null")]
    public void RenderPage_ProjectsSupportedSoftMaskInsideType3GlyphProgram(string modeName, OfficeSoftMaskMode expectedMode, string transferEntries) {
        string type3Font = "5 0 obj\n<< /Type /Font /Subtype /Type3 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 6 0 R >> /Encoding << /Differences [65 /A] >> /FirstChar 65 /LastChar 65 /Widths [500] /Resources << /ExtGState << /GS1 7 0 R >> >> >>\nendobj";
        string glyphA = BuildStreamObject(6, "<<", "500 0 d0 /GS1 gs 0 0 500 700 re f");
        string graphicsState = "7 0 obj\n<< /Type /ExtGState /SMask << /S /" + modeName + " /G 8 0 R /BC [0] " + transferEntries + " >> >>\nendobj";
        string softMask = BuildStreamObject(8, "<< /Type /XObject /Subtype /Form /BBox [0 0 500 700] /Group << /Type /Group /S /Transparency /I true /CS /DeviceGray >> /Resources << >>", "0 0 500 700 re f");
        byte[] pdf = BuildSingleStreamPdf("BT /FType3 18 Tf 20 100 Td (A) Tj ET", "<< /Font << /FType3 5 0 R >> >>", type3Font, glyphA, graphicsState, softMask);

        PdfPageRenderResult result = Assert.Single(PdfPageImageRenderer.RenderPages(pdf));
        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);
        OfficeDrawingEffectGroup effect = Assert.Single(drawing.Elements.OfType<OfficeDrawingEffectGroup>());

        Assert.NotNull(effect.SoftMask);
        Assert.Equal(expectedMode, effect.SoftMask!.Mode);
        Assert.Single(effect.Drawing.Elements.OfType<OfficeDrawingShape>());
        Assert.Single(effect.SoftMask.Drawing.Elements.OfType<OfficeDrawingShape>());
        Assert.DoesNotContain(result.CapabilityDiagnostics, diagnostic => diagnostic.Code == PdfRenderCapabilities.Type3FontSubstitutionId);
        OfficeColor pixel = OfficeDrawingRasterRenderer.Render(drawing).GetPixel(24, 94);
        Assert.True(pixel.R < 20 && pixel.G < 20 && pixel.B < 20);
    }

    [Fact]
    public void RenderPage_TreatsExplicitNullSoftMaskGroupFlagsAsDefaultFalse() {
        string graphicsState = "7 0 obj\n<< /Type /ExtGState /SMask << /S /Alpha /G 8 0 R >> >>\nendobj";
        string softMask = BuildStreamObject(8, "<< /Type /XObject /Subtype /Form /BBox [0 0 100 100] /Group << /Type /Group /S /Transparency /I null /K null /CS /DeviceGray >> /Resources << >>", "0 0 100 100 re f");
        byte[] pdf = BuildSingleStreamPdf("/GS1 gs 0 0 100 100 re f", "<< /ExtGState << /GS1 7 0 R >> >>", graphicsState, softMask);

        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);
        OfficeDrawingEffectGroup effect = Assert.Single(drawing.Elements.OfType<OfficeDrawingEffectGroup>());

        Assert.NotNull(effect.SoftMask);
        Assert.Single(effect.SoftMask!.Drawing.Elements.OfType<OfficeDrawingShape>());
    }

    [Fact]
    public void RenderPage_RestoresType3BlendEffectAtGraphicsStateBoundary() {
        string type3Font = "5 0 obj\n<< /Type /Font /Subtype /Type3 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 6 0 R >> /Encoding << /Differences [65 /A] >> /FirstChar 65 /LastChar 65 /Widths [500] /Resources << /ExtGState << /GS1 7 0 R >> >> >>\nendobj";
        string glyphA = BuildStreamObject(6, "<<", "500 0 d0 q /GS1 gs 0 0 200 700 re f Q 300 0 200 700 re f");
        string graphicsState = "7 0 obj\n<< /Type /ExtGState /BM /Multiply >>\nendobj";
        byte[] pdf = BuildSingleStreamPdf("BT /FType3 18 Tf 20 100 Td (A) Tj ET", "<< /Font << /FType3 5 0 R >> >>", type3Font, glyphA, graphicsState);

        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);

        Assert.Single(drawing.Elements.OfType<OfficeDrawingEffectGroup>());
        Assert.Single(drawing.Elements, element => element is not OfficeDrawingEffectGroup);
    }

    [Fact]
    public void RenderPage_ProjectsBlendEffectFromNestedFormInsideType3Glyph() {
        string type3Font = "5 0 obj\n<< /Type /Font /Subtype /Type3 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 6 0 R >> /Encoding << /Differences [65 /A] >> /FirstChar 65 /LastChar 65 /Widths [500] /Resources << /XObject << /Fm1 7 0 R >> >> >>\nendobj";
        string glyphA = BuildStreamObject(6, "<<", "500 0 d0 /Fm1 Do");
        string form = BuildStreamObject(7, "<< /Type /XObject /Subtype /Form /BBox [0 0 500 700] /Resources << /ExtGState << /GS1 8 0 R >> >>", "/GS1 gs 0 0 500 700 re f");
        string graphicsState = "8 0 obj\n<< /Type /ExtGState /BM /Screen >>\nendobj";
        byte[] pdf = BuildSingleStreamPdf("BT /FType3 18 Tf 20 100 Td (A) Tj ET", "<< /Font << /FType3 5 0 R >> >>", type3Font, glyphA, form, graphicsState);

        PdfPageRenderResult result = Assert.Single(PdfPageImageRenderer.RenderPages(pdf));
        OfficeDrawing drawing = BlendedPageContent(PdfPageImageRenderer.RenderPage(pdf));
        OfficeDrawingEffectGroup effect = Assert.Single(drawing.Elements.OfType<OfficeDrawingEffectGroup>());

        Assert.Equal(OfficeBlendMode.Screen, effect.BlendMode);
        Assert.DoesNotContain(result.CapabilityDiagnostics, diagnostic => diagnostic.Code == PdfRenderCapabilities.Type3FontSubstitutionId);
    }

    [Fact]
    public void RenderPage_PreservesType3EffectRestorationAcrossDeepNestedForms() {
        string type3Font = "5 0 obj\n<< /Type /Font /Subtype /Type3 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 6 0 R >> /Encoding << /Differences [65 /A] >> /FirstChar 65 /LastChar 65 /Widths [500] /Resources << /XObject << /Fm1 7 0 R >> >> >>\nendobj";
        string glyphA = BuildStreamObject(6, "<<", "500 0 d0 /Fm1 Do");
        string form1 = BuildStreamObject(7, "<< /Type /XObject /Subtype /Form /BBox [0 0 500 700] /Resources << /XObject << /Fm2 8 0 R >> >>", "/Fm2 Do");
        string form2 = BuildStreamObject(8, "<< /Type /XObject /Subtype /Form /BBox [0 0 500 700] /Resources << /ExtGState << /GS1 9 0 R >> >>", "q /GS1 gs 0 0 200 700 re f Q 300 0 200 700 re f");
        string graphicsState = "9 0 obj\n<< /Type /ExtGState /BM /Screen >>\nendobj";
        byte[] pdf = BuildSingleStreamPdf("BT /FType3 18 Tf 20 100 Td (A) Tj ET", "<< /Font << /FType3 5 0 R >> >>", type3Font, glyphA, form1, form2, graphicsState);

        OfficeDrawing drawing = BlendedPageContent(PdfPageImageRenderer.RenderPage(pdf));
        OfficeDrawingEffectGroup effect = Assert.Single(drawing.Elements.OfType<OfficeDrawingEffectGroup>());

        Assert.Equal(OfficeBlendMode.Screen, effect.BlendMode);
        Assert.Single(effect.Drawing.Elements.OfType<OfficeDrawingShape>());
        Assert.Single(drawing.Elements, element => element is not OfficeDrawingEffectGroup);
    }

    [Fact]
    public void RenderPage_ProjectsBlendEffectForRasterImageInsideType3Glyph() {
        string type3Font = "5 0 obj\n<< /Type /Font /Subtype /Type3 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 6 0 R >> /Encoding << /Differences [65 /A] >> /FirstChar 65 /LastChar 65 /Widths [500] /Resources << /ExtGState << /GS1 7 0 R >> /XObject << /Im1 8 0 R >> >> >>\nendobj";
        string glyphA = BuildStreamObject(6, "<<", "500 0 d0 /GS1 gs q 500 0 0 700 0 0 cm /Im1 Do Q");
        string graphicsState = "7 0 obj\n<< /Type /ExtGState /BM /Overlay >>\nendobj";
        string image = BuildStreamObject(8, "<< /Type /XObject /Subtype /Image /Width 1 /Height 1 /ColorSpace /DeviceGray /BitsPerComponent 8", "x");
        byte[] pdf = BuildSingleStreamPdf("BT /FType3 18 Tf 20 100 Td (A) Tj ET", "<< /Font << /FType3 5 0 R >> >>", type3Font, glyphA, graphicsState, image);

        PdfPageRenderResult result = Assert.Single(PdfPageImageRenderer.RenderPages(pdf));
        OfficeDrawing drawing = BlendedPageContent(PdfPageImageRenderer.RenderPage(pdf));
        OfficeDrawingEffectGroup effect = Assert.Single(drawing.Elements.OfType<OfficeDrawingEffectGroup>());

        Assert.Equal(OfficeBlendMode.Overlay, effect.BlendMode);
        Assert.Single(effect.Drawing.Images);
        Assert.DoesNotContain(result.CapabilityDiagnostics, diagnostic => diagnostic.Code == PdfRenderCapabilities.Type3FontSubstitutionId);
    }

    [Fact]
    public void RenderPage_AppliesType3SoftMaskAtGraphicsStateTransform() {
        string type3Font = "5 0 obj\n<< /Type /Font /Subtype /Type3 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 6 0 R >> /Encoding << /Differences [65 /A] >> /FirstChar 65 /LastChar 65 /Widths [500] /Resources << /ExtGState << /GS1 7 0 R >> /XObject << /Im1 8 0 R >> >> >>\nendobj";
        string glyphA = BuildStreamObject(6, "<<", "500 0 d0 q 500 0 0 700 0 0 cm /GS1 gs /Im1 Do Q");
        string graphicsState = "7 0 obj\n<< /Type /ExtGState /SMask << /S /Alpha /G 9 0 R >> >>\nendobj";
        string image = BuildStreamObject(8, "<< /Type /XObject /Subtype /Image /Width 1 /Height 1 /ColorSpace /DeviceGray /BitsPerComponent 8", "x");
        string softMask = BuildStreamObject(9, "<< /Type /XObject /Subtype /Form /BBox [0 0 1 1] /Group << /Type /Group /S /Transparency >> /Resources << >>", "0 0 1 1 re f");
        byte[] pdf = BuildSingleStreamPdf("BT /FType3 18 Tf 20 100 Td (A) Tj ET", "<< /Font << /FType3 5 0 R >> >>", type3Font, glyphA, graphicsState, image, softMask);

        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);
        OfficeColor pixel = OfficeDrawingRasterRenderer.Render(drawing).GetPixel(24, 94);

        Assert.True(pixel.R < 150 && pixel.G < 150 && pixel.B < 150);
    }

    [Fact]
    public void RenderPage_ProjectsNestedSoftMaskThroughFormInsideType3Glyph() {
        string type3Font = "5 0 obj\n<< /Type /Font /Subtype /Type3 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 6 0 R >> /Encoding << /Differences [65 /A] >> /FirstChar 65 /LastChar 65 /Widths [500] /Resources << /ExtGState << /GS1 7 0 R >> >> >>\nendobj";
        string glyphA = BuildStreamObject(6, "<<", "500 0 d0 /GS1 gs 0 0 500 700 re f");
        string outerState = "7 0 obj\n<< /Type /ExtGState /SMask << /S /Alpha /G 8 0 R >> >>\nendobj";
        string outerMask = BuildStreamObject(8, "<< /Type /XObject /Subtype /Form /BBox [0 0 500 700] /Group << /Type /Group /S /Transparency /I true /CS /DeviceGray >> /Resources << /XObject << /Fm1 9 0 R >> >>", "/Fm1 Do");
        string nestedForm = BuildStreamObject(9, "<< /Type /XObject /Subtype /Form /BBox [0 0 500 700] /Resources << /ExtGState << /GS2 10 0 R >> >>", "/GS2 gs 0 0 500 700 re f");
        string nestedState = "10 0 obj\n<< /Type /ExtGState /SMask << /S /Alpha /G 11 0 R >> >>\nendobj";
        string nestedMask = BuildStreamObject(11, "<< /Type /XObject /Subtype /Form /BBox [0 0 500 700] /Group << /Type /Group /S /Transparency /I true /CS /DeviceGray >> /Resources << >>", "0 0 500 350 re f");
        byte[] pdf = BuildSingleStreamPdf("BT /FType3 18 Tf 20 100 Td (A) Tj ET", "<< /Font << /FType3 5 0 R >> >>", type3Font, glyphA, outerState, outerMask, nestedForm, nestedState, nestedMask);

        PdfPageRenderResult result = Assert.Single(PdfPageImageRenderer.RenderPages(pdf));
        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);
        OfficeDrawingEffectGroup outerEffect = Assert.Single(drawing.Elements.OfType<OfficeDrawingEffectGroup>());
        OfficeDrawingEffectGroup nestedEffect = Assert.Single(outerEffect.SoftMask!.Drawing.Elements.OfType<OfficeDrawingEffectGroup>());

        Assert.NotNull(nestedEffect.SoftMask);
        Assert.DoesNotContain(result.CapabilityDiagnostics, diagnostic => diagnostic.Code == PdfRenderCapabilities.Type3FontSubstitutionId);
    }

    [Fact]
    public void RenderPage_FailsClosedForUnsupportedTransparencyGroupInsideType3SoftMask() {
        string type3Font = "5 0 obj\n<< /Type /Font /Subtype /Type3 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 6 0 R >> /Encoding << /Differences [65 /A] >> /FirstChar 65 /LastChar 65 /Widths [500] /Resources << /ExtGState << /GS1 7 0 R >> >> >>\nendobj";
        string glyphA = BuildStreamObject(6, "<<", "500 0 d0 /GS1 gs 0 0 500 700 re f");
        string outerState = "7 0 obj\n<< /Type /ExtGState /SMask << /S /Alpha /G 8 0 R >> >>\nendobj";
        string outerMask = BuildStreamObject(8, "<< /Type /XObject /Subtype /Form /BBox [0 0 500 700] /Group << /Type /Group /S /Transparency >> /Resources << /XObject << /Fm1 9 0 R >> >>", "/Fm1 Do");
        string unsupportedGroup = BuildStreamObject(9, "<< /Type /XObject /Subtype /Form /BBox [0 0 500 700] /Group << /Type /Group /S /Transparency /I false /K false /CS /DeviceRGB >> /Resources << >>", "0 0 500 700 re f");
        byte[] pdf = BuildSingleStreamPdf("BT /FType3 18 Tf 20 100 Td (A) Tj ET", "<< /Font << /FType3 5 0 R >> >>", type3Font, glyphA, outerState, outerMask, unsupportedGroup);

        AssertType3FallsBackWithoutNativeShapes(pdf);
    }

    [Fact]
    public void RenderPage_FailsClosedForIsolatedTransparencyGroupInsideType3SoftMask() {
        string type3Font = "5 0 obj\n<< /Type /Font /Subtype /Type3 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 6 0 R >> /Encoding << /Differences [65 /A] >> /FirstChar 65 /LastChar 65 /Widths [500] /Resources << /ExtGState << /GS1 7 0 R >> >> >>\nendobj";
        string glyphA = BuildStreamObject(6, "<<", "500 0 d0 /GS1 gs 0 0 500 700 re f");
        string outerState = "7 0 obj\n<< /Type /ExtGState /SMask << /S /Alpha /G 8 0 R >> >>\nendobj";
        string outerMask = BuildStreamObject(8, "<< /Type /XObject /Subtype /Form /BBox [0 0 500 700] /Group << /Type /Group /S /Transparency >> /Resources << /XObject << /Fm1 9 0 R >> >>", "/Fm1 Do");
        string isolatedGroup = BuildStreamObject(9, "<< /Type /XObject /Subtype /Form /BBox [0 0 500 700] /Group << /Type /Group /S /Transparency /I true /K false /CS /DeviceRGB >> /Resources << >>", "0 0 500 700 re f");
        byte[] pdf = BuildSingleStreamPdf("BT /FType3 18 Tf 20 100 Td (A) Tj ET", "<< /Font << /FType3 5 0 R >> >>", type3Font, glyphA, outerState, outerMask, isolatedGroup);

        AssertType3FallsBackWithoutNativeShapes(pdf);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void RenderPage_FailsClosedForUndecodableImageInsideType3SoftMask(bool inlineImage) {
        string type3Font = "5 0 obj\n<< /Type /Font /Subtype /Type3 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 6 0 R >> /Encoding << /Differences [65 /A] >> /FirstChar 65 /LastChar 65 /Widths [500] /Resources << /ExtGState << /GS1 7 0 R >> >> >>\nendobj";
        string glyphA = BuildStreamObject(6, "<<", "500 0 d0 /GS1 gs 0 0 500 700 re f");
        string outerState = "7 0 obj\n<< /Type /ExtGState /SMask << /S /Alpha /G 8 0 R >> >>\nendobj";
        string maskResources = inlineImage ? "<< >>" : "<< /XObject << /Im1 9 0 R >> >>";
        string maskContent = inlineImage
            ? "BI /W 1 /H 1 /CS /RGB /BPC 8 /F /Bogus ID x EI"
            : "/Im1 Do";
        string outerMask = BuildStreamObject(8, "<< /Type /XObject /Subtype /Form /BBox [0 0 500 700] /Group << /Type /Group /S /Transparency >> /Resources " + maskResources, maskContent);
        var objects = new List<string> { type3Font, glyphA, outerState, outerMask };
        if (!inlineImage) {
            objects.Add(BuildStreamObject(9, "<< /Type /XObject /Subtype /Image /Width 1 /Height 1 /ColorSpace /DeviceRGB /BitsPerComponent 8 /Filter /Bogus", "x"));
        }
        byte[] pdf = BuildSingleStreamPdf("BT /FType3 18 Tf 20 100 Td (A) Tj ET", "<< /Font << /FType3 5 0 R >> >>", objects.ToArray());

        AssertType3FallsBackWithoutNativeShapes(pdf);
    }

    [Theory]
    [InlineData("/Missing sh", "", null)]
    [InlineData("/Sh1 sh", "/Shading << /Sh1 9 0 R >>", "9 0 obj\n<< /ShadingType 2 /ColorSpace /DeviceRGB /Coords [0 0 500 0] /Function << /FunctionType 2 /Domain [0 1] /C0 [1 0 0] /C1 [0 0 1] /N 2 >> /Extend [true true] >>\nendobj")]
    public void RenderPage_FailsClosedForUnsupportedDirectShadingInsideType3SoftMask(string maskContent, string shadingResources, string? shadingObject) {
        string type3Font = "5 0 obj\n<< /Type /Font /Subtype /Type3 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 6 0 R >> /Encoding << /Differences [65 /A] >> /FirstChar 65 /LastChar 65 /Widths [500] /Resources << /ExtGState << /GS1 7 0 R >> >> >>\nendobj";
        string glyphA = BuildStreamObject(6, "<<", "500 0 d0 /GS1 gs 0 0 500 700 re f");
        string outerState = "7 0 obj\n<< /Type /ExtGState /SMask << /S /Alpha /G 8 0 R >> >>\nendobj";
        string outerMask = BuildStreamObject(8, "<< /Type /XObject /Subtype /Form /BBox [0 0 500 700] /Group << /Type /Group /S /Transparency >> /Resources << " + shadingResources + " >>", maskContent);
        var objects = new List<string> { type3Font, glyphA, outerState, outerMask };
        if (shadingObject != null) objects.Add(shadingObject);
        byte[] pdf = BuildSingleStreamPdf("BT /FType3 18 Tf 20 100 Td (A) Tj ET", "<< /Font << /FType3 5 0 R >> >>", objects.ToArray());

        AssertType3FallsBackWithoutNativeShapes(pdf);
    }

    [Fact]
    public void RenderPage_FailsClosedForCyclicSoftMaskInsideNestedType3MaskGlyph() {
        string outerFont = "5 0 obj\n<< /Type /Font /Subtype /Type3 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 6 0 R >> /Encoding << /Differences [65 /A] >> /FirstChar 65 /LastChar 65 /Widths [500] /Resources << /ExtGState << /GS1 7 0 R >> >> >>\nendobj";
        string outerGlyph = BuildStreamObject(6, "<<", "500 0 d0 /GS1 gs 0 0 500 700 re f");
        string outerState = "7 0 obj\n<< /Type /ExtGState /SMask << /S /Alpha /G 8 0 R >> >>\nendobj";
        string outerMask = BuildStreamObject(8, "<< /Type /XObject /Subtype /Form /BBox [0 0 500 700] /Group << /Type /Group /S /Transparency >> /Resources << /Font << /Nested 9 0 R >> >>", "BT /Nested 500 Tf (B) Tj ET");
        string nestedFont = "9 0 obj\n<< /Type /Font /Subtype /Type3 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /B 10 0 R >> /Encoding << /Differences [66 /B] >> /FirstChar 66 /LastChar 66 /Widths [500] /Resources << /ExtGState << /GS2 11 0 R >> >> >>\nendobj";
        string nestedGlyph = BuildStreamObject(10, "<<", "500 0 d0 /GS2 gs 0 0 500 700 re f");
        string nestedState = "11 0 obj\n<< /Type /ExtGState /SMask << /S /Alpha /G 8 0 R >> >>\nendobj";
        byte[] pdf = BuildSingleStreamPdf("BT /FType3 18 Tf 20 100 Td (A) Tj ET", "<< /Font << /FType3 5 0 R >> >>", outerFont, outerGlyph, outerState, outerMask, nestedFont, nestedGlyph, nestedState);

        AssertType3FallsBackWithoutNativeShapes(pdf);
    }

    [Fact]
    public void RenderPage_FailsClosedForMissingPatternInsideNestedType3SoftMaskGlyph() {
        string outerFont = "5 0 obj\n<< /Type /Font /Subtype /Type3 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 6 0 R >> /Encoding << /Differences [65 /A] >> /FirstChar 65 /LastChar 65 /Widths [500] /Resources << /ExtGState << /GS1 7 0 R >> >> >>\nendobj";
        string outerGlyph = BuildStreamObject(6, "<<", "500 0 d0 /GS1 gs 0 0 500 700 re f");
        string outerState = "7 0 obj\n<< /Type /ExtGState /SMask << /S /Alpha /G 8 0 R >> >>\nendobj";
        string outerMask = BuildStreamObject(8, "<< /Type /XObject /Subtype /Form /BBox [0 0 500 700] /Group << /Type /Group /S /Transparency >> /Resources << /Font << /Nested 9 0 R >> >>", "BT /Nested 500 Tf (B) Tj ET");
        string nestedFont = "9 0 obj\n<< /Type /Font /Subtype /Type3 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /B 10 0 R >> /Encoding << /Differences [66 /B] >> /FirstChar 66 /LastChar 66 /Widths [500] /Resources << /Pattern << >> >> >>\nendobj";
        string nestedGlyph = BuildStreamObject(10, "<<", "500 0 d0 /Pattern cs /Missing scn 0 0 500 700 re f");
        byte[] pdf = BuildSingleStreamPdf("BT /FType3 18 Tf 20 100 Td (A) Tj ET", "<< /Font << /FType3 5 0 R >> >>", outerFont, outerGlyph, outerState, outerMask, nestedFont, nestedGlyph);

        AssertType3FallsBackWithoutNativeShapes(pdf);
    }

    [Theory]
    [InlineData("/Pattern cs /Missing scn /Fm1 Do", "0 0 500 700 re f")]
    [InlineData("/Pattern CS /Missing SCN /Fm1 Do", "10 w 0 0 m 500 700 l S")]
    public void RenderPage_FailsClosedForInheritedPatternStateThroughSoftMaskForms(string maskContent, string nestedGlyphContent) {
        string outerFont = "5 0 obj\n<< /Type /Font /Subtype /Type3 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 6 0 R >> /Encoding << /Differences [65 /A] >> /FirstChar 65 /LastChar 65 /Widths [500] /Resources << /ExtGState << /GS1 7 0 R >> >> >>\nendobj";
        string outerGlyph = BuildStreamObject(6, "<<", "500 0 d0 /GS1 gs 0 0 500 700 re f");
        string outerState = "7 0 obj\n<< /Type /ExtGState /SMask << /S /Alpha /G 8 0 R >> >>\nendobj";
        string outerMask = BuildStreamObject(8, "<< /Type /XObject /Subtype /Form /BBox [0 0 500 700] /Group << /Type /Group /S /Transparency >> /Resources << /XObject << /Fm1 9 0 R >> >>", maskContent);
        string nestedForm = BuildStreamObject(9, "<< /Type /XObject /Subtype /Form /BBox [0 0 500 700] /Resources << /Font << /Nested 10 0 R >> >>", "BT /Nested 500 Tf (B) Tj ET");
        string nestedFont = "10 0 obj\n<< /Type /Font /Subtype /Type3 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /B 11 0 R >> /Encoding << /Differences [66 /B] >> /FirstChar 66 /LastChar 66 /Widths [500] /Resources << >> >>\nendobj";
        string nestedGlyph = BuildStreamObject(11, "<<", "500 0 d0 " + nestedGlyphContent);
        byte[] pdf = BuildSingleStreamPdf("BT /FType3 18 Tf 20 100 Td (A) Tj ET", "<< /Font << /FType3 5 0 R >> >>", outerFont, outerGlyph, outerState, outerMask, nestedForm, nestedFont, nestedGlyph);

        AssertType3FallsBackWithoutNativeShapes(pdf);
    }

    [Fact]
    public void RenderPage_ProjectsInheritedTilingPatternThroughSoftMaskFormType3Glyph() {
        string outerFont = "5 0 obj\n<< /Type /Font /Subtype /Type3 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 6 0 R >> /Encoding << /Differences [65 /A] >> /FirstChar 65 /LastChar 65 /Widths [500] /Resources << /ExtGState << /GS1 7 0 R >> >> >>\nendobj";
        string outerGlyph = BuildStreamObject(6, "<<", "500 0 d0 /GS1 gs 0 0 500 700 re f");
        string outerState = "7 0 obj\n<< /Type /ExtGState /SMask << /S /Alpha /G 8 0 R >> >>\nendobj";
        string outerMask = BuildStreamObject(8, "<< /Type /XObject /Subtype /Form /BBox [0 0 500 700] /Group << /Type /Group /S /Transparency /I true >> /Resources << /XObject << /Fm1 9 0 R >> /Pattern << /P1 12 0 R >> >>", "/Pattern cs /P1 scn /Fm1 Do");
        string nestedForm = BuildStreamObject(9, "<< /Type /XObject /Subtype /Form /BBox [0 0 500 700] /Resources << /Font << /Nested 10 0 R >> >>", "BT /Nested 500 Tf (B) Tj ET");
        string nestedFont = "10 0 obj\n<< /Type /Font /Subtype /Type3 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /B 11 0 R >> /Encoding << /Differences [66 /B] >> /FirstChar 66 /LastChar 66 /Widths [500] /Resources << >> >>\nendobj";
        string nestedGlyph = BuildStreamObject(11, "<<", "500 0 d0 0 0 500 700 re f");
        string pattern = BuildStreamObject(12, "<< /Type /Pattern /PatternType 1 /PaintType 1 /TilingType 1 /BBox [0 0 5 5] /XStep 5 /YStep 5 /Resources << >>", "0 g 0 0 5 5 re f");
        byte[] pdf = BuildSingleStreamPdf("BT /FType3 18 Tf 20 100 Td (A) Tj ET", "<< /Font << /FType3 5 0 R >> >>", outerFont, outerGlyph, outerState, outerMask, nestedForm, nestedFont, nestedGlyph, pattern);

        PdfPageRenderResult result = Assert.Single(PdfPageImageRenderer.RenderPages(pdf));
        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);

        Assert.DoesNotContain(result.CapabilityDiagnostics, diagnostic => diagnostic.Code == PdfRenderCapabilities.Type3FontSubstitutionId);
        Assert.Contains(drawing.Elements, element => element is OfficeDrawingEffectGroup);
    }

    [Fact]
    public void RenderPage_ClipsType3SoftMaskValidationToRootGroupBoundingBox() {
        string outerFont = "5 0 obj\n<< /Type /Font /Subtype /Type3 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 6 0 R >> /Encoding << /Differences [65 /A] >> /FirstChar 65 /LastChar 65 /Widths [500] /Resources << /ExtGState << /GS1 7 0 R >> >> >>\nendobj";
        string outerGlyph = BuildStreamObject(6, "<<", "500 0 d0 /GS1 gs 0 0 500 700 re f");
        string outerState = "7 0 obj\n<< /Type /ExtGState /SMask << /S /Alpha /G 8 0 R >> >>\nendobj";
        string outerMask = BuildStreamObject(8, "<< /Type /XObject /Subtype /Form /BBox [0 0 100 100] /Group << /Type /Group /S /Transparency /I true >> /Resources << /Font << /Nested 9 0 R >> >>", "BT /Nested 50 Tf 200 200 Td (B) Tj ET 0 0 100 100 re f");
        string nestedFont = "9 0 obj\n<< /Type /Font /Subtype /Type3 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /B 10 0 R >> /Encoding << /Differences [66 /B] >> /FirstChar 66 /LastChar 66 /Widths [500] /Resources << /XObject << /Bad 11 0 R >> >> >>\nendobj";
        string nestedGlyph = BuildStreamObject(10, "<<", "500 0 d0 /Bad Do");
        string unsupportedGroup = BuildStreamObject(11, "<< /Type /XObject /Subtype /Form /BBox [0 0 500 700] /Group << /Type /Group /S /Transparency /I true /CS /DeviceRGB >> /Resources << >>", "0 0 500 700 re f");
        byte[] pdf = BuildSingleStreamPdf("BT /FType3 18 Tf 20 100 Td (A) Tj ET", "<< /Font << /FType3 5 0 R >> >>", outerFont, outerGlyph, outerState, outerMask, nestedFont, nestedGlyph, unsupportedGroup);

        PdfPageRenderResult result = Assert.Single(PdfPageImageRenderer.RenderPages(pdf));

        Assert.DoesNotContain(result.CapabilityDiagnostics, diagnostic => diagnostic.Code == PdfRenderCapabilities.Type3FontSubstitutionId);
    }

    [Fact]
    public void RenderPage_UsesVisualHeightForRotatedType3SoftMaskValidation() {
        string outerFont = "5 0 obj\n<< /Type /Font /Subtype /Type3 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 6 0 R >> /Encoding << /Differences [65 /A] >> /FirstChar 65 /LastChar 65 /Widths [500] /Resources << /ExtGState << /GS1 7 0 R >> >> >>\nendobj";
        string outerGlyph = BuildStreamObject(6, "<<", "500 0 d0 /GS1 gs 0 0 500 700 re f");
        string outerState = "7 0 obj\n<< /Type /ExtGState /SMask << /S /Alpha /G 8 0 R >> >>\nendobj";
        string outerMask = BuildStreamObject(8, "<< /Type /XObject /Subtype /Form /BBox [0 0 240 200] /Group << /Type /Group /S /Transparency /I true >> /Resources << /Font << /Nested 9 0 R >> >>", "BT /Nested 50 Tf 20 100 Td (B) Tj ET");
        string nestedFont = "9 0 obj\n<< /Type /Font /Subtype /Type3 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /B 10 0 R >> /Encoding << /Differences [66 /B] >> /FirstChar 66 /LastChar 66 /Widths [500] /Resources << >> >>\nendobj";
        string nestedGlyph = BuildStreamObject(10, "<<", "500 0 d0 0 0 500 700 re f");
        byte[] pdf = BuildSingleStreamPdfWithPageEntries("BT /FType3 18 Tf 20 100 Td (A) Tj ET", "<< /Font << /FType3 5 0 R >> >>", "/Rotate 90", outerFont, outerGlyph, outerState, outerMask, nestedFont, nestedGlyph);

        PdfPageRenderResult result = Assert.Single(PdfPageImageRenderer.RenderPages(pdf));
        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);

        Assert.Equal(200D, drawing.Width);
        Assert.Equal(240D, drawing.Height);
        Assert.DoesNotContain(result.CapabilityDiagnostics, diagnostic => diagnostic.Code == PdfRenderCapabilities.Type3FontSubstitutionId);
    }

    [Fact]
    public void RenderPage_BoundsAggregateContentAcrossSoftMaskType3Recursion() {
        const string pageContent = "BT /FType3 18 Tf 20 100 Td (A) Tj ET";
        const string outerGlyphContent = "500 0 d0 /GS1 gs 0 0 500 700 re f";
        const string outerMaskContent = "BT /Nested 500 Tf (B) Tj ET";
        const string nestedGlyphContent = "500 0 d0 /GS2 gs 0 0 500 700 re f";
        string nestedMaskContent = new string(' ', 96) + "0 0 500 700 re f";
        string outerFont = "5 0 obj\n<< /Type /Font /Subtype /Type3 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 6 0 R >> /Encoding << /Differences [65 /A] >> /FirstChar 65 /LastChar 65 /Widths [500] /Resources << /ExtGState << /GS1 7 0 R >> >> >>\nendobj";
        string outerGlyph = BuildStreamObject(6, "<<", outerGlyphContent);
        string outerState = "7 0 obj\n<< /Type /ExtGState /SMask << /S /Alpha /G 8 0 R >> >>\nendobj";
        string outerMask = BuildStreamObject(8, "<< /Type /XObject /Subtype /Form /BBox [0 0 500 700] /Group << /Type /Group /S /Transparency >> /Resources << /Font << /Nested 9 0 R >> >>", outerMaskContent);
        string nestedFont = "9 0 obj\n<< /Type /Font /Subtype /Type3 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /B 10 0 R >> /Encoding << /Differences [66 /B] >> /FirstChar 66 /LastChar 66 /Widths [500] /Resources << /ExtGState << /GS2 11 0 R >> >> >>\nendobj";
        string nestedGlyph = BuildStreamObject(10, "<<", nestedGlyphContent);
        string nestedState = "11 0 obj\n<< /Type /ExtGState /SMask << /S /Alpha /G 12 0 R >> >>\nendobj";
        string nestedMask = BuildStreamObject(12, "<< /Type /XObject /Subtype /Form /BBox [0 0 500 700] /Group << /Type /Group /S /Transparency >> /Resources << >>", nestedMaskContent);
        byte[] pdf = BuildSingleStreamPdf(pageContent, "<< /Font << /FType3 5 0 R >> >>", outerFont, outerGlyph, outerState, outerMask, nestedFont, nestedGlyph, nestedState, nestedMask);
        int aggregateContentBytes = pageContent.Length + outerGlyphContent.Length + outerMaskContent.Length + nestedGlyphContent.Length + nestedMaskContent.Length;
        PdfReadDocument document = PdfReadDocument.Open(pdf, new PdfLoadOptions {
            Limits = new PdfReadLimits { MaxPageContentBytes = aggregateContentBytes - 1 }
        });

        OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() => document.Pages[0].ToDrawing());

        Assert.Equal(nameof(PdfReadLimits.MaxPageContentBytes), exception.LimitName);
        Assert.Equal(aggregateContentBytes - 1, exception.Limit);
    }

    [Fact]
    public void RenderPage_SharesContentBudgetWithType3SoftMaskValidation() {
        const string pageContent = "BT /FType3 18 Tf 20 100 Td (A) Tj ET";
        const string glyphContent = "500 0 d0 /GS1 gs 0 0 500 700 re f";
        string maskContent = new string(' ', 96) + "0 0 500 700 re f";
        string type3Font = "5 0 obj\n<< /Type /Font /Subtype /Type3 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 6 0 R >> /Encoding << /Differences [65 /A] >> /FirstChar 65 /LastChar 65 /Widths [500] /Resources << /ExtGState << /GS1 7 0 R >> >> >>\nendobj";
        string glyph = BuildStreamObject(6, "<<", glyphContent);
        string graphicsState = "7 0 obj\n<< /Type /ExtGState /SMask << /S /Alpha /G 8 0 R >> >>\nendobj";
        string mask = BuildStreamObject(8, "<< /Type /XObject /Subtype /Form /BBox [0 0 500 700] /Group << /Type /Group /S /Transparency /I true /CS /DeviceGray >> /Resources << >>", maskContent);
        byte[] pdf = BuildSingleStreamPdf(pageContent, "<< /Font << /FType3 5 0 R >> >>", type3Font, glyph, graphicsState, mask);
        int aggregateContentBytes = pageContent.Length + glyphContent.Length + maskContent.Length;
        PdfReadDocument document = PdfReadDocument.Open(pdf, new PdfLoadOptions {
            Limits = new PdfReadLimits { MaxPageContentBytes = aggregateContentBytes - 1 }
        });

        OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() => document.Pages[0].ToDrawing());

        Assert.Equal(nameof(PdfReadLimits.MaxPageContentBytes), exception.LimitName);
        Assert.Equal(aggregateContentBytes - 1, exception.Limit);
    }

    [Fact]
    public void RenderPage_SharesType3InvocationBudgetWithSoftMaskValidation() {
        string outerFont = "5 0 obj\n<< /Type /Font /Subtype /Type3 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 6 0 R >> /Encoding << /Differences [65 /A] >> /FirstChar 65 /LastChar 65 /Widths [500] /Resources << /ExtGState << /GS1 7 0 R >> >> >>\nendobj";
        string outerGlyph = BuildStreamObject(6, "<<", "500 0 d0 /GS1 gs 0 0 500 700 re f");
        string outerState = "7 0 obj\n<< /Type /ExtGState /SMask << /S /Alpha /G 8 0 R >> >>\nendobj";
        string outerMask = BuildStreamObject(8, "<< /Type /XObject /Subtype /Form /BBox [0 0 500 700] /Group << /Type /Group /S /Transparency >> /Resources << /Font << /Nested 9 0 R >> >>", "BT /Nested 500 Tf (B) Tj ET");
        string nestedFont = "9 0 obj\n<< /Type /Font /Subtype /Type3 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /B 10 0 R >> /Encoding << /Differences [66 /B] >> /FirstChar 66 /LastChar 66 /Widths [500] /Resources << >> >>\nendobj";
        string nestedGlyph = BuildStreamObject(10, "<<", "500 0 d0 0 0 500 700 re f");
        byte[] pdf = BuildSingleStreamPdf("BT /FType3 18 Tf 20 100 Td (A) Tj ET", "<< /Font << /FType3 5 0 R >> >>", outerFont, outerGlyph, outerState, outerMask, nestedFont, nestedGlyph);
        PdfReadDocument document = PdfReadDocument.Open(pdf, new PdfLoadOptions {
            Limits = new PdfReadLimits { MaxType3GlyphInvocationsPerPage = 1 }
        });

        OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() => document.Pages[0].ToDrawing());

        Assert.Equal(nameof(PdfReadLimits.MaxType3GlyphInvocationsPerPage), exception.LimitName);
        Assert.Equal(1, exception.Limit);
        Assert.Equal(2, exception.Actual);
    }

    [Fact]
    public void RenderPage_PreservesCallerDepthForType3SoftMaskValidation() {
        string type3Font = "5 0 obj\n<< /Type /Font /Subtype /Type3 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 6 0 R >> /Encoding << /Differences [65 /A] >> /FirstChar 65 /LastChar 65 /Widths [500] /Resources << /XObject << /Fm1 7 0 R >> >> >>\nendobj";
        string glyphA = BuildStreamObject(6, "<<", "500 0 d0 /Fm1 Do");
        string firstForm = BuildStreamObject(7, "<< /Type /XObject /Subtype /Form /BBox [0 0 500 700] /Resources << /XObject << /Fm2 8 0 R >> >>", "/Fm2 Do");
        string secondForm = BuildStreamObject(8, "<< /Type /XObject /Subtype /Form /BBox [0 0 500 700] /Resources << /ExtGState << /GS1 9 0 R >> >>", "/GS1 gs 0 0 500 700 re f");
        string graphicsState = "9 0 obj\n<< /Type /ExtGState /SMask << /S /Alpha /G 10 0 R >> >>\nendobj";
        string softMask = BuildStreamObject(10, "<< /Type /XObject /Subtype /Form /BBox [0 0 500 700] /Group << /Type /Group /S /Transparency >> /Resources << >>", "0 0 500 700 re f");
        byte[] pdf = BuildSingleStreamPdf("BT /FType3 18 Tf 20 100 Td (A) Tj ET", "<< /Font << /FType3 5 0 R >> >>", type3Font, glyphA, firstForm, secondForm, graphicsState, softMask);
        PdfReadDocument document = PdfReadDocument.Open(pdf, new PdfLoadOptions {
            Limits = new PdfReadLimits { MaxContentNestingDepth = 3 }
        });

        OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() => document.Pages[0].ToDrawing());

        Assert.Equal(nameof(PdfReadLimits.MaxContentNestingDepth), exception.LimitName);
        Assert.Equal(3, exception.Limit);
    }

    [Fact]
    public void RenderPage_RevalidatesType3SoftMaskForEachRenderingTransform() {
        string outerFont = "5 0 obj\n<< /Type /Font /Subtype /Type3 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 6 0 R >> /Encoding << /Differences [65 /A] >> /FirstChar 65 /LastChar 65 /Widths [500] /Resources << /ExtGState << /GS1 7 0 R >> >> >>\nendobj";
        string outerGlyph = BuildStreamObject(6, "<<", "500 0 d0 q /GS1 gs 0 0 250 700 re f Q q 2 0 0 1 0 0 cm /GS1 gs 250 0 250 700 re f Q");
        string graphicsState = "7 0 obj\n<< /Type /ExtGState /SMask << /S /Alpha /G 8 0 R >> >>\nendobj";
        string softMask = BuildStreamObject(8, "<< /Type /XObject /Subtype /Form /BBox [0 0 500 700] /Group << /Type /Group /S /Transparency /I true /CS /DeviceGray >> /Resources << /Font << /Nested 9 0 R >> >>", "BT /Nested 500 Tf (B) Tj ET");
        string nestedFont = "9 0 obj\n<< /Type /Font /Subtype /Type3 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /B 10 0 R >> /Encoding << /Differences [66 /B] >> /FirstChar 66 /LastChar 66 /Widths [500] /Resources << /Pattern << /P1 11 0 R >> >> >>\nendobj";
        string nestedGlyph = BuildStreamObject(10, "<<", "500 0 d0 /Pattern CS /P1 SCN 10 w 0 0 m 500 700 l S");
        string radialPattern = "11 0 obj\n<< /Type /Pattern /PatternType 2 /Shading << /ShadingType 3 /ColorSpace /DeviceRGB /Coords [250 350 0 250 350 250] /Function << /FunctionType 2 /Domain [0 1] /C0 [1 0 0] /C1 [0 0 1] /N 1 >> /Extend [true true] >> >>\nendobj";
        byte[] pdf = BuildSingleStreamPdf("BT /FType3 18 Tf 20 100 Td (A) Tj ET", "<< /Font << /FType3 5 0 R >> >>", outerFont, outerGlyph, graphicsState, softMask, nestedFont, nestedGlyph, radialPattern);

        AssertType3FallsBackWithoutNativeShapes(pdf);
    }

    [Fact]
    public void RenderPage_PropagatesNestedType3DepthThroughSoftMaskCacheHits() {
        string outerFont = "5 0 obj\n<< /Type /Font /Subtype /Type3 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 6 0 R >> /Encoding << /Differences [65 /A] >> /FirstChar 65 /LastChar 65 /Widths [500] /Resources << /ExtGState << /GS1 7 0 R /GS0 11 0 R >> /XObject << /Fm1 12 0 R >> >> >>\nendobj";
        string outerGlyph = BuildStreamObject(6, "<<", "500 0 d0 /GS1 gs 0 0 250 700 re f /GS0 gs /Fm1 Do");
        string graphicsState = "7 0 obj\n<< /Type /ExtGState /SMask << /S /Alpha /G 8 0 R >> >>\nendobj";
        string softMask = BuildStreamObject(8, "<< /Type /XObject /Subtype /Form /BBox [0 0 500 700] /Group << /Type /Group /S /Transparency /I true /CS /DeviceGray >> /Resources << /Font << /Nested 9 0 R >> >>", "BT /Nested 500 Tf (B) Tj ET");
        string nestedFont = "9 0 obj\n<< /Type /Font /Subtype /Type3 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /B 10 0 R >> /Encoding << /Differences [66 /B] >> /FirstChar 66 /LastChar 66 /Widths [500] /Resources << >> >>\nendobj";
        string nestedGlyph = BuildStreamObject(10, "<<", "500 0 d0 0 0 500 700 re f");
        string clearSoftMask = "11 0 obj\n<< /Type /ExtGState /SMask /None >>\nendobj";
        string nestedForm = BuildStreamObject(12, "<< /Type /XObject /Subtype /Form /BBox [0 0 500 700] /Resources << /ExtGState << /GS1 7 0 R >> >>", "/GS1 gs 250 0 250 700 re f");
        byte[] pdf = BuildSingleStreamPdf("BT /FType3 18 Tf 20 100 Td (A) Tj ET", "<< /Font << /FType3 5 0 R >> >>", outerFont, outerGlyph, graphicsState, softMask, nestedFont, nestedGlyph, clearSoftMask, nestedForm);
        PdfReadDocument document = PdfReadDocument.Open(pdf, new PdfLoadOptions {
            Limits = new PdfReadLimits { MaxContentNestingDepth = 3 }
        });

        OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() => document.Pages[0].ToDrawing());

        Assert.Equal(nameof(PdfReadLimits.MaxContentNestingDepth), exception.LimitName);
        Assert.Equal(3, exception.Limit);
    }

    [Fact]
    public void RenderPage_FailsClosedForUndecodableNestedSoftMaskInsideType3Glyph() {
        string type3Font = "5 0 obj\n<< /Type /Font /Subtype /Type3 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 6 0 R >> /Encoding << /Differences [65 /A] >> /FirstChar 65 /LastChar 65 /Widths [500] /Resources << /ExtGState << /GS1 7 0 R >> >> >>\nendobj";
        string glyphA = BuildStreamObject(6, "<<", "500 0 d0 /GS1 gs 0 0 500 700 re f");
        string outerState = "7 0 obj\n<< /Type /ExtGState /SMask << /S /Alpha /G 8 0 R >> >>\nendobj";
        string outerMask = BuildStreamObject(8, "<< /Type /XObject /Subtype /Form /BBox [0 0 500 700] /Group << /Type /Group /S /Transparency >> /Resources << /ExtGState << /GS2 9 0 R >> >>", "/GS2 gs 0 0 500 700 re f");
        string nestedState = "9 0 obj\n<< /Type /ExtGState /SMask << /S /Alpha /G 10 0 R >> >>\nendobj";
        string nestedMask = BuildStreamObject(10, "<< /Type /XObject /Subtype /Form /BBox [0 0 500 700] /Group << /Type /Group /S /Transparency >> /Filter /FlateDecode /Resources << >>", "not-valid-encoded-data");
        byte[] pdf = BuildSingleStreamPdf("BT /FType3 18 Tf 20 100 Td (A) Tj ET", "<< /Font << /FType3 5 0 R >> >>", type3Font, glyphA, outerState, outerMask, nestedState, nestedMask);

        AssertType3FallsBackWithoutNativeShapes(pdf);
    }

    [Fact]
    public void RenderPage_PreservesDecodedStreamLimitForNestedSoftMaskInsideType3Glyph() {
        string type3Font = "5 0 obj\n<< /Type /Font /Subtype /Type3 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 6 0 R >> /Encoding << /Differences [65 /A] >> /FirstChar 65 /LastChar 65 /Widths [500] /Resources << /ExtGState << /GS1 7 0 R >> >> >>\nendobj";
        string glyphA = BuildStreamObject(6, "<<", "500 0 d0 /GS1 gs 0 0 500 700 re f");
        string outerState = "7 0 obj\n<< /Type /ExtGState /SMask << /S /Alpha /G 8 0 R >> >>\nendobj";
        string outerMask = BuildStreamObject(8, "<< /Type /XObject /Subtype /Form /BBox [0 0 500 700] /Group << /Type /Group /S /Transparency >> /Resources << /ExtGState << /GS2 9 0 R >> >>", "/GS2 gs 0 0 500 700 re f");
        string nestedState = "9 0 obj\n<< /Type /ExtGState /SMask << /S /Alpha /G 10 0 R >> >>\nendobj";
        string nestedMask = BuildStreamObject(10, "<< /Type /XObject /Subtype /Form /BBox [0 0 500 700] /Group << /Type /Group /S /Transparency >> /Resources << >>", new string(' ', 128) + "0 0 500 700 re f");
        byte[] pdf = BuildSingleStreamPdf("BT /FType3 18 Tf 20 100 Td (A) Tj ET", "<< /Font << /FType3 5 0 R >> >>", type3Font, glyphA, outerState, outerMask, nestedState, nestedMask);
        PdfReadDocument document = PdfReadDocument.Open(pdf, new PdfLoadOptions {
            Limits = new PdfReadLimits { MaxDecodedStreamBytes = 64 }
        });

        OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() => document.Pages[0].ToDrawing());

        Assert.Equal(nameof(PdfReadLimits.MaxDecodedStreamBytes), exception.LimitName);
        Assert.Equal(64, exception.Limit);
    }

    [Fact]
    public void RenderPage_FailsClosedForCyclicNestedSoftMaskInsideType3Glyph() {
        string type3Font = "5 0 obj\n<< /Type /Font /Subtype /Type3 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 6 0 R >> /Encoding << /Differences [65 /A] >> /FirstChar 65 /LastChar 65 /Widths [500] /Resources << /ExtGState << /GS1 7 0 R >> >> >>\nendobj";
        string glyphA = BuildStreamObject(6, "<<", "500 0 d0 /GS1 gs 0 0 500 700 re f");
        string outerState = "7 0 obj\n<< /Type /ExtGState /SMask << /S /Alpha /G 8 0 R >> >>\nendobj";
        string recursiveMask = BuildStreamObject(8, "<< /Type /XObject /Subtype /Form /BBox [0 0 500 700] /Group << /Type /Group /S /Transparency >> /Resources << /ExtGState << /GS2 9 0 R >> >>", "/GS2 gs 0 0 500 700 re f");
        string nestedState = "9 0 obj\n<< /Type /ExtGState /SMask << /S /Alpha /G 8 0 R >> >>\nendobj";
        byte[] pdf = BuildSingleStreamPdf("BT /FType3 18 Tf 20 100 Td (A) Tj ET", "<< /Font << /FType3 5 0 R >> >>", type3Font, glyphA, outerState, recursiveMask, nestedState);

        AssertType3FallsBackWithoutNativeShapes(pdf);
    }

    [Theory]
    [InlineData("/UnsupportedFilter")]
    [InlineData("/FlateDecode")]
    public void RenderPage_FailsClosedForUndecodableType3SoftMaskGroup(string filter) {
        string type3Font = "5 0 obj\n<< /Type /Font /Subtype /Type3 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 6 0 R >> /Encoding << /Differences [65 /A] >> /FirstChar 65 /LastChar 65 /Widths [500] /Resources << /ExtGState << /GS1 7 0 R >> >> >>\nendobj";
        string glyphA = BuildStreamObject(6, "<<", "500 0 d0 /GS1 gs 0 0 500 700 re f");
        string graphicsState = "7 0 obj\n<< /Type /ExtGState /SMask << /S /Alpha /G 8 0 R >> >>\nendobj";
        string softMask = BuildStreamObject(8, "<< /Type /XObject /Subtype /Form /BBox [0 0 500 700] /Group << /Type /Group /S /Transparency >> /Filter " + filter + " /Resources << >>", "not-valid-encoded-data");
        byte[] pdf = BuildSingleStreamPdf("BT /FType3 18 Tf 20 100 Td (A) Tj ET", "<< /Font << /FType3 5 0 R >> >>", type3Font, glyphA, graphicsState, softMask);

        AssertType3FallsBackWithoutNativeShapes(pdf);
    }

    [Fact]
    public void RenderPage_PreservesDecodedStreamLimitForType3SoftMaskGroup() {
        string type3Font = "5 0 obj\n<< /Type /Font /Subtype /Type3 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 6 0 R >> /Encoding << /Differences [65 /A] >> /FirstChar 65 /LastChar 65 /Widths [500] /Resources << /ExtGState << /GS1 7 0 R >> >> >>\nendobj";
        string glyphA = BuildStreamObject(6, "<<", "500 0 d0 /GS1 gs 0 0 500 700 re f");
        string graphicsState = "7 0 obj\n<< /Type /ExtGState /SMask << /S /Alpha /G 8 0 R >> >>\nendobj";
        string softMask = BuildStreamObject(8, "<< /Type /XObject /Subtype /Form /BBox [0 0 500 700] /Group << /Type /Group /S /Transparency >> /Resources << >>", new string(' ', 128) + "0 0 500 700 re f");
        byte[] pdf = BuildSingleStreamPdf("BT /FType3 18 Tf 20 100 Td (A) Tj ET", "<< /Font << /FType3 5 0 R >> >>", type3Font, glyphA, graphicsState, softMask);
        PdfReadDocument document = PdfReadDocument.Open(pdf, new PdfLoadOptions {
            Limits = new PdfReadLimits { MaxDecodedStreamBytes = 64 }
        });

        OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() => document.Pages[0].ToDrawing());

        Assert.Equal(nameof(PdfReadLimits.MaxDecodedStreamBytes), exception.LimitName);
        Assert.Equal(64, exception.Limit);
    }

    [Theory]
    [InlineData("/BM /UnknownBlend")]
    [InlineData("/SMask << /S /Alpha >>")]
    public void RenderPage_FailsClosedForUnsupportedType3GraphicsEffect(string graphicsStateEntries) {
        string type3Font = "5 0 obj\n<< /Type /Font /Subtype /Type3 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 6 0 R >> /Encoding << /Differences [65 /A] >> /FirstChar 65 /LastChar 65 /Widths [500] /Resources << /ExtGState << /GS1 7 0 R >> >> >>\nendobj";
        string glyphA = BuildStreamObject(6, "<<", "500 0 d0 /GS1 gs 0 0 500 700 re f");
        string graphicsState = "7 0 obj\n<< /Type /ExtGState " + graphicsStateEntries + " >>\nendobj";
        byte[] pdf = BuildSingleStreamPdf("BT /FType3 18 Tf 20 100 Td (A) Tj ET", "<< /Font << /FType3 5 0 R >> >>", type3Font, glyphA, graphicsState);

        AssertType3FallsBackWithoutNativeShapes(pdf);
    }

    [Fact]
    public void RenderPage_FailsClosedForType3SoftMaskTransferFunction() {
        string type3Font = "5 0 obj\n<< /Type /Font /Subtype /Type3 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 6 0 R >> /Encoding << /Differences [65 /A] >> /FirstChar 65 /LastChar 65 /Widths [500] /Resources << /ExtGState << /GS1 7 0 R >> >> >>\nendobj";
        string glyphA = BuildStreamObject(6, "<<", "500 0 d0 /GS1 gs 0 0 500 700 re f");
        string graphicsState = "7 0 obj\n<< /Type /ExtGState /SMask << /S /Alpha /G 8 0 R /TR 9 0 R >> >>\nendobj";
        string softMask = BuildStreamObject(8, "<< /Type /XObject /Subtype /Form /BBox [0 0 500 700] /Group << /Type /Group /S /Transparency >> /Resources << >>", "0 0 500 700 re f");
        string transferFunction = "9 0 obj\n<< /FunctionType 2 /Domain [0 1] /C0 [1] /C1 [0] /N 1 >>\nendobj";
        byte[] pdf = BuildSingleStreamPdf("BT /FType3 18 Tf 20 100 Td (A) Tj ET", "<< /Font << /FType3 5 0 R >> >>", type3Font, glyphA, graphicsState, softMask, transferFunction);

        AssertType3FallsBackWithoutNativeShapes(pdf);
    }

    [Theory]
    [InlineData("/K true")]
    [InlineData("/I /False")]
    [InlineData("/CS /DeviceCMYK")]
    public void RenderPage_FailsClosedForUnsupportedType3SoftMaskGroupSemantics(string groupEntries) {
        string type3Font = "5 0 obj\n<< /Type /Font /Subtype /Type3 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 6 0 R >> /Encoding << /Differences [65 /A] >> /FirstChar 65 /LastChar 65 /Widths [500] /Resources << /ExtGState << /GS1 7 0 R >> >> >>\nendobj";
        string glyphA = BuildStreamObject(6, "<<", "500 0 d0 /GS1 gs 0 0 500 700 re f");
        string graphicsState = "7 0 obj\n<< /Type /ExtGState /SMask << /S /Alpha /G 8 0 R >> >>\nendobj";
        string softMask = BuildStreamObject(8, "<< /Type /XObject /Subtype /Form /BBox [0 0 500 700] /Group << /Type /Group /S /Transparency " + groupEntries + " >> /Resources << >>", "0 0 500 700 re f");
        byte[] pdf = BuildSingleStreamPdf("BT /FType3 18 Tf 20 100 Td (A) Tj ET", "<< /Font << /FType3 5 0 R >> >>", type3Font, glyphA, graphicsState, softMask);

        AssertType3FallsBackWithoutNativeShapes(pdf);
    }

    [Theory]
    [InlineData("/DeviceGray", "[0 0 0]")]
    [InlineData("/DeviceRGB", "[0]")]
    public void RenderPage_FailsClosedForMismatchedType3SoftMaskBackdrop(string colorSpace, string backdrop) {
        string type3Font = "5 0 obj\n<< /Type /Font /Subtype /Type3 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 6 0 R >> /Encoding << /Differences [65 /A] >> /FirstChar 65 /LastChar 65 /Widths [500] /Resources << /ExtGState << /GS1 7 0 R >> >> >>\nendobj";
        string glyphA = BuildStreamObject(6, "<<", "500 0 d0 /GS1 gs 0 0 500 700 re f");
        string graphicsState = "7 0 obj\n<< /Type /ExtGState /SMask << /S /Luminosity /G 8 0 R /BC " + backdrop + " >> >>\nendobj";
        string softMask = BuildStreamObject(8, "<< /Type /XObject /Subtype /Form /BBox [0 0 500 700] /Group << /Type /Group /S /Transparency /CS " + colorSpace + " >> /Resources << >>", "0 0 500 700 re f");
        byte[] pdf = BuildSingleStreamPdf("BT /FType3 18 Tf 20 100 Td (A) Tj ET", "<< /Font << /FType3 5 0 R >> >>", type3Font, glyphA, graphicsState, softMask);

        AssertType3FallsBackWithoutNativeShapes(pdf);
    }

    [Fact]
    public void RenderPage_FailsClosedForRecursiveType3SoftMask() {
        string type3Font = "5 0 obj\n<< /Type /Font /Subtype /Type3 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 6 0 R >> /Encoding << /Differences [65 /A] >> /FirstChar 65 /LastChar 65 /Widths [500] /Resources << /ExtGState << /GS1 7 0 R >> >> >>\nendobj";
        string glyphA = BuildStreamObject(6, "<<", "500 0 d0 /GS1 gs 0 0 500 700 re f");
        string graphicsState = "7 0 obj\n<< /Type /ExtGState /SMask << /S /Alpha /G 8 0 R >> >>\nendobj";
        string softMask = BuildStreamObject(8, "<< /Type /XObject /Subtype /Form /BBox [0 0 500 700] /Group << /Type /Group /S /Transparency >> /Resources << /Font << /FType3 5 0 R >> >>", "BT /FType3 500 Tf (A) Tj ET");
        byte[] pdf = BuildSingleStreamPdf("BT /FType3 18 Tf 20 100 Td (A) Tj ET", "<< /Font << /FType3 5 0 R >> >>", type3Font, glyphA, graphicsState, softMask);

        AssertType3FallsBackWithoutNativeShapes(pdf);
    }

    [Fact]
    public void RenderPage_FailsClosedWhenUncoloredType3GlyphProgramUsesPatternPaint() {
        string type3Font = "5 0 obj\n<< /Type /Font /Subtype /Type3 /PaintType 2 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 6 0 R >> /Encoding << /Differences [65 /A] >> /FirstChar 65 /LastChar 65 /Widths [500] /Resources << /Pattern << /P1 7 0 R >> >> >>\nendobj";
        string glyphA = BuildStreamObject(6, "<<", "500 0 d0 /Pattern cs /P1 scn 0 0 500 700 re f");
        string pattern = BuildStreamObject(7, "<< /Type /Pattern /PatternType 1 /PaintType 1 /TilingType 1 /BBox [0 0 1 1] /XStep 1 /YStep 1 /Resources << >>", "0 0 1 1 re f");
        byte[] pdf = BuildSingleStreamPdf("BT /FType3 18 Tf 20 100 Td (A) Tj ET", "<< /Font << /FType3 5 0 R >> >>", type3Font, glyphA, pattern);

        AssertType3FallsBackWithoutNativeShapes(pdf);
    }

    [Fact]
    public void RenderPage_FailsClosedWhenUncoloredType3GlyphInvokesColoredPatternGlyph() {
        string outerFont = "5 0 obj\n<< /Type /Font /Subtype /Type3 /PaintType 2 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 6 0 R >> /Encoding << /Differences [65 /A] >> /FirstChar 65 /LastChar 65 /Widths [500] /Resources << /Font << /Nested 7 0 R >> >> >>\nendobj";
        string outerGlyph = BuildStreamObject(6, "<<", "500 0 d0 BT /Nested 500 Tf (B) Tj ET");
        string nestedFont = "7 0 obj\n<< /Type /Font /Subtype /Type3 /PaintType 1 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /B 8 0 R >> /Encoding << /Differences [66 /B] >> /FirstChar 66 /LastChar 66 /Widths [500] /Resources << /Pattern << /P1 9 0 R >> >> >>\nendobj";
        string nestedGlyph = BuildStreamObject(8, "<<", "500 0 d0 /Pattern cs /P1 scn 0 0 500 700 re f");
        string pattern = BuildStreamObject(9, "<< /Type /Pattern /PatternType 1 /PaintType 1 /TilingType 1 /BBox [0 0 10 10] /XStep 10 /YStep 10 /Resources << >>", "1 0 0 rg 0 0 10 10 re f");
        byte[] pdf = BuildSingleStreamPdf("0 0 1 rg BT /FType3 18 Tf 20 100 Td (A) Tj ET", "<< /Font << /FType3 5 0 R >> >>", outerFont, outerGlyph, nestedFont, nestedGlyph, pattern);

        AssertType3FallsBackWithoutNativeShapes(pdf);
    }

    [Fact]
    public void RenderPage_ProjectsUncoloredType3GlyphNestedInsideUncoloredType3Glyph() {
        string outerFont = "5 0 obj\n<< /Type /Font /Subtype /Type3 /PaintType 2 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 6 0 R >> /Encoding << /Differences [65 /A] >> /FirstChar 65 /LastChar 65 /Widths [500] /Resources << /Font << /Nested 7 0 R >> >> >>\nendobj";
        string outerGlyph = BuildStreamObject(6, "<<", "500 0 d0 BT /Nested 500 Tf (B) Tj ET");
        string nestedFont = "7 0 obj\n<< /Type /Font /Subtype /Type3 /PaintType 2 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /B 8 0 R >> /Encoding << /Differences [66 /B] >> /FirstChar 66 /LastChar 66 /Widths [500] /Resources << >> >>\nendobj";
        string nestedGlyph = BuildStreamObject(8, "<<", "500 0 d0 0 0 500 700 re f");
        byte[] pdf = BuildSingleStreamPdf("0 0 1 rg BT /FType3 18 Tf 20 100 Td (A) Tj ET", "<< /Font << /FType3 5 0 R >> >>", outerFont, outerGlyph, nestedFont, nestedGlyph);

        PdfPageRenderResult result = Assert.Single(PdfPageImageRenderer.RenderPages(pdf));
        OfficeRasterImage raster = OfficeDrawingRasterRenderer.Render(PdfPageImageRenderer.RenderPage(pdf));

        Assert.DoesNotContain(result.CapabilityDiagnostics, diagnostic => diagnostic.Code == PdfRenderCapabilities.Type3FontSubstitutionId);
        Assert.Equal(OfficeColor.Blue, raster.GetPixel(23, 95));
    }

    [Theory]
    [InlineData("/DeviceRGB cs /P1 scn 0 0 500 700 re f")]
    [InlineData("/DeviceRGB CS /P1 SCN 20 w 0 0 500 700 re S")]
    public void RenderPage_FailsClosedWhenType3PatternNameIsOutsidePatternColorSpace(string glyphContent) {
        string type3Font = "5 0 obj\n<< /Type /Font /Subtype /Type3 /PaintType 1 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 6 0 R >> /Encoding << /Differences [65 /A] >> /FirstChar 65 /LastChar 65 /Widths [500] /Resources << /Pattern << /P1 7 0 R >> >> >>\nendobj";
        string glyphA = BuildStreamObject(6, "<<", "500 0 d0 " + glyphContent);
        string pattern = BuildStreamObject(7, "<< /Type /Pattern /PatternType 1 /PaintType 1 /TilingType 1 /BBox [0 0 10 10] /XStep 10 /YStep 10 /Resources << >>", "1 0 0 rg 0 0 10 10 re f");
        byte[] pdf = BuildSingleStreamPdf("BT /FType3 18 Tf 20 100 Td (A) Tj ET", "<< /Font << /FType3 5 0 R >> >>", type3Font, glyphA, pattern);

        AssertType3FallsBackWithoutNativeShapes(pdf);
    }

    [Fact]
    public void RenderPage_ProjectsTilingPatternPaintInsideColoredType3GlyphProgram() {
        string type3Font = "5 0 obj\n<< /Type /Font /Subtype /Type3 /PaintType 1 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 6 0 R >> /Encoding << /Differences [65 /A] >> /FirstChar 65 /LastChar 65 /Widths [500] /Resources << /Pattern << /P1 7 0 R >> >> >>\nendobj";
        string glyphA = BuildStreamObject(6, "<<", "500 0 d0 /Pattern cs /P1 scn 0 0 500 700 re f");
        string pattern = BuildStreamObject(7, "<< /Type /Pattern /PatternType 1 /PaintType 1 /TilingType 1 /BBox [0 0 10 10] /XStep 10 /YStep 10 /Resources << >>", "1 0 0 rg 0 0 10 10 re f");
        byte[] pdf = BuildSingleStreamPdf("BT /FType3 18 Tf 20 100 Td (A) Tj ET", "<< /Font << /FType3 5 0 R >> >>", type3Font, glyphA, pattern);

        PdfPageRenderResult result = Assert.Single(PdfPageImageRenderer.RenderPages(pdf));
        OfficeRasterImage raster = OfficeDrawingRasterRenderer.Render(PdfPageImageRenderer.RenderPage(pdf));

        Assert.DoesNotContain(result.CapabilityDiagnostics, diagnostic => diagnostic.Code == PdfRenderCapabilities.Type3FontSubstitutionId);
        Assert.Equal(OfficeColor.Red, raster.GetPixel(24, 94));
    }

    [Fact]
    public void RenderPage_ProjectsShadingPatternPaintInsideColoredType3GlyphProgram() {
        string type3Font = "5 0 obj\n<< /Type /Font /Subtype /Type3 /PaintType 1 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 6 0 R >> /Encoding << /Differences [65 /A] >> /FirstChar 65 /LastChar 65 /Widths [500] /Resources << /Pattern << /P1 7 0 R >> >> >>\nendobj";
        string glyphA = BuildStreamObject(6, "<<", "500 0 d0 /Pattern cs /P1 scn 0 0 500 700 re f");
        string pattern = "7 0 obj\n<< /Type /Pattern /PatternType 2 /Shading << /ShadingType 2 /ColorSpace /DeviceRGB /Coords [0 0 500 0] /Function << /FunctionType 2 /Domain [0 1] /C0 [0 0 1] /C1 [0 0 1] /N 1 >> /Extend [true true] >> >>\nendobj";
        byte[] pdf = BuildSingleStreamPdf("BT /FType3 18 Tf 20 100 Td (A) Tj ET", "<< /Font << /FType3 5 0 R >> >>", type3Font, glyphA, pattern);

        PdfPageRenderResult result = Assert.Single(PdfPageImageRenderer.RenderPages(pdf));
        OfficeRasterImage raster = OfficeDrawingRasterRenderer.Render(PdfPageImageRenderer.RenderPage(pdf));

        Assert.DoesNotContain(result.CapabilityDiagnostics, diagnostic => diagnostic.Code == PdfRenderCapabilities.Type3FontSubstitutionId);
        Assert.Equal(OfficeColor.Blue, raster.GetPixel(24, 94));
    }

    [Fact]
    public void RenderPages_FailsClosedForIccShadingPatternInsideColoredType3Glyph() {
        string type3Font = "5 0 obj\n<< /Type /Font /Subtype /Type3 /PaintType 1 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 6 0 R >> /Encoding << /Differences [65 /A] >> /FirstChar 65 /LastChar 65 /Widths [500] /Resources << /Pattern << /P1 7 0 R >> >> >>\nendobj";
        string glyphA = BuildStreamObject(6, "<<", "500 0 d0 /Pattern cs /P1 scn 0 0 500 700 re f");
        string pattern = "7 0 obj\n<< /Type /Pattern /PatternType 2 /Shading << /ShadingType 2 /ColorSpace [/ICCBased 8 0 R] /Coords [0 0 500 0] /Function << /FunctionType 2 /Domain [0 1] /C0 [0 0 1] /C1 [0 0 1] /N 1 >> /Extend [true true] >> >>\nendobj";
        string profile = BuildStreamObject(8, "<< /N 3 /Alternate /DeviceRGB", "fixture-icc-profile");
        byte[] pdf = BuildSingleStreamPdf("BT /FType3 18 Tf 20 100 Td (A) Tj ET", "<< /Font << /FType3 5 0 R >> >>", type3Font, glyphA, pattern, profile);

        PdfPageRenderResult result = Assert.Single(PdfPageImageRenderer.RenderPages(pdf));

        Assert.Contains(result.CapabilityDiagnostics, diagnostic => diagnostic.Code == PdfRenderCapabilities.Type3FontSubstitutionId);
        Assert.Contains(result.CapabilityDiagnostics, diagnostic => diagnostic.Code == PdfRenderCapabilities.UnsupportedShadingId);
        Assert.Contains(result.CapabilityDiagnostics, diagnostic => diagnostic.Code == PdfRenderCapabilities.IccColorSpaceId && diagnostic.Subject == "P1");
    }

    [Fact]
    public void RenderPage_ProjectsNestedTilingPatternInsideColoredType3Glyph() {
        string type3Font = "5 0 obj\n<< /Type /Font /Subtype /Type3 /PaintType 1 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 6 0 R >> /Encoding << /Differences [65 /A] >> /FirstChar 65 /LastChar 65 /Widths [500] /Resources << /Pattern << /P1 7 0 R >> >> >>\nendobj";
        string glyphA = BuildStreamObject(6, "<<", "500 0 d0 /Pattern cs /P1 scn 0 0 500 700 re f");
        string outerPattern = BuildStreamObject(7, "<< /Type /Pattern /PatternType 1 /PaintType 1 /TilingType 1 /BBox [0 0 10 10] /XStep 10 /YStep 10 /Resources << /Pattern << /P2 8 0 R >> >>", "/Pattern cs /P2 scn 0 0 10 10 re f");
        string nestedPattern = BuildStreamObject(8, "<< /Type /Pattern /PatternType 1 /PaintType 1 /TilingType 1 /BBox [0 0 10 10] /XStep 10 /YStep 10 /Resources << >>", "1 0 0 rg 0 0 10 10 re f");
        byte[] pdf = BuildSingleStreamPdf("BT /FType3 18 Tf 20 100 Td (A) Tj ET", "<< /Font << /FType3 5 0 R >> >>", type3Font, glyphA, outerPattern, nestedPattern);

        PdfPageRenderResult result = Assert.Single(PdfPageImageRenderer.RenderPages(pdf));
        OfficeRasterImage raster = OfficeDrawingRasterRenderer.Render(PdfPageImageRenderer.RenderPage(pdf));

        Assert.DoesNotContain(result.CapabilityDiagnostics, diagnostic => diagnostic.Code == PdfRenderCapabilities.Type3FontSubstitutionId);
        Assert.Equal(OfficeColor.Red, raster.GetPixel(24, 94));
    }

    [Theory]
    [InlineData("/Pattern", "/Bogus /P2 scn", "<< /Type /Pattern /PatternType 1 /PaintType 1 /TilingType 1 /BBox [0 0 10 10] /XStep 10 /YStep 10 /Resources << >>")]
    [InlineData("/PatternRgb [ /Pattern /DeviceRGB ]", "/Bogus 1 0 0 /P2 scn", "<< /Type /Pattern /PatternType 1 /PaintType 2 /TilingType 1 /BBox [0 0 10 10] /XStep 10 /YStep 10 /Resources << >>")]
    public void RenderPage_FailsClosedForNonnumericNestedPatternSelectionOperands(
        string nestedColorSpace,
        string nestedSelection,
        string nestedPatternDictionary) {
        string type3Font = "5 0 obj\n<< /Type /Font /Subtype /Type3 /PaintType 1 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 6 0 R >> /Encoding << /Differences [65 /A] >> /FirstChar 65 /LastChar 65 /Widths [500] /Resources << /Pattern << /P1 7 0 R >> >> >>\nendobj";
        string glyphA = BuildStreamObject(6, "<<", "500 0 d0 /Pattern cs /P1 scn 0 0 500 700 re f");
        string outerPattern = BuildStreamObject(7, "<< /Type /Pattern /PatternType 1 /PaintType 1 /TilingType 1 /BBox [0 0 10 10] /XStep 10 /YStep 10 /Resources << /ColorSpace << /Nested " + nestedColorSpace + " >> /Pattern << /P2 8 0 R >> >>", "/Nested cs " + nestedSelection + " 0 0 10 10 re f");
        string nestedPattern = BuildStreamObject(8, nestedPatternDictionary, "1 0 0 rg 0 0 10 10 re f");
        byte[] pdf = BuildSingleStreamPdf("BT /FType3 18 Tf 20 100 Td (A) Tj ET", "<< /Font << /FType3 5 0 R >> >>", type3Font, glyphA, outerPattern, nestedPattern);

        AssertType3FallsBackWithoutNativeShapes(pdf);
    }

    [Fact]
    public void RenderPage_AccountsForPatternDepthOnStrictCacheHits() {
        string type3Font = "5 0 obj\n<< /Type /Font /Subtype /Type3 /PaintType 1 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 6 0 R >> /Encoding << /Differences [65 /A] >> /FirstChar 65 /LastChar 65 /Widths [500] /Resources << /Pattern << /P1 7 0 R >> /XObject << /Fm1 8 0 R >> >> >>\nendobj";
        string glyphA = BuildStreamObject(6, "<<", "500 0 d0 /Pattern cs /P1 scn 0 0 250 700 re f /Fm1 Do");
        string pattern = BuildStreamObject(7, "<< /Type /Pattern /PatternType 1 /PaintType 1 /TilingType 1 /BBox [0 0 10 10] /XStep 10 /YStep 10 /Resources << >>", "1 0 0 rg 0 0 10 10 re f");
        string form = BuildStreamObject(8, "<< /Type /XObject /Subtype /Form /BBox [0 0 500 700]", "/Pattern cs /P1 scn 250 0 250 700 re f");
        byte[] pdf = BuildSingleStreamPdf("BT /FType3 18 Tf 20 100 Td (A) Tj ET", "<< /Font << /FType3 5 0 R >> >>", type3Font, glyphA, pattern, form);
        PdfReadDocument document = PdfReadDocument.Open(pdf, new PdfLoadOptions {
            Limits = new PdfReadLimits { MaxContentNestingDepth = 2 }
        });

        OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() => document.Pages[0].ToDrawing());

        Assert.Equal(nameof(PdfReadLimits.MaxContentNestingDepth), exception.LimitName);
        Assert.Equal(2, exception.Limit);
    }

    [Fact]
    public void RenderPage_DoesNotReusePermissivePatternCacheForType3Validation() {
        string resources = "5 0 obj\n<< /Font << /FType3 6 0 R /FBase 9 0 R >> /Pattern << /P1 8 0 R >> >>\nendobj";
        string type3Font = "6 0 obj\n<< /Type /Font /Subtype /Type3 /PaintType 1 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 7 0 R >> /Encoding << /Differences [65 /A] >> /FirstChar 65 /LastChar 65 /Widths [500] /Resources 5 0 R >>\nendobj";
        string glyphA = BuildStreamObject(7, "<<", "500 0 d0 /Pattern cs /P1 scn 0 0 500 700 re f");
        string pattern = BuildStreamObject(8, "<< /Type /Pattern /PatternType 1 /PaintType 1 /TilingType 1 /BBox [0 0 10 10] /XStep 10 /YStep 10 /Resources 5 0 R", "BT /FBase 8 Tf (tile) Tj ET");
        string baseFont = "9 0 obj\n<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>\nendobj";
        byte[] pdf = BuildSingleStreamPdf(
            "/Pattern cs /P1 scn 0 0 10 10 re f BT /FType3 18 Tf 20 100 Td (A) Tj ET",
            "5 0 R",
            resources,
            type3Font,
            glyphA,
            pattern,
            baseFont);

        AssertType3FallsBackWithoutNativeShapes(pdf);
    }

    [Fact]
    public void RenderPage_RejectsMalformedPathOperandsFromPermissivePatternCache() {
        string resources = "5 0 obj\n<< /Font << /FType3 6 0 R >> /Pattern << /P1 8 0 R >> >>\nendobj";
        string type3Font = "6 0 obj\n<< /Type /Font /Subtype /Type3 /PaintType 1 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 7 0 R >> /Encoding << /Differences [65 /A] >> /FirstChar 65 /LastChar 65 /Widths [500] /Resources 5 0 R >>\nendobj";
        string glyphA = BuildStreamObject(7, "<<", "500 0 d0 /Pattern cs /P1 scn 0 0 500 700 re f");
        string pattern = BuildStreamObject(8, "<< /Type /Pattern /PatternType 1 /PaintType 1 /TilingType 1 /BBox [0 0 10 10] /XStep 10 /YStep 10 /Resources << >>", "99 0 0 10 10 re f");
        byte[] pdf = BuildSingleStreamPdf("/Pattern cs /P1 scn 0 0 10 10 re f BT /FType3 18 Tf 20 100 Td (A) Tj ET", "5 0 R", resources, type3Font, glyphA, pattern);

        AssertType3FallsBackWithoutNativeShapes(pdf);
    }

    [Theory]
    [InlineData("/Pattern cs /P2 scn 0 0 10 10 re f")]
    [InlineData("/Pattern CS /P2 SCN 1 w 0 0 10 10 re S")]
    public void RenderPage_FailsClosedForUntintedNestedUncoloredPattern(string nestedPaint) {
        string type3Font = "5 0 obj\n<< /Type /Font /Subtype /Type3 /PaintType 1 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 6 0 R >> /Encoding << /Differences [65 /A] >> /FirstChar 65 /LastChar 65 /Widths [500] /Resources << /Pattern << /P1 7 0 R >> >> >>\nendobj";
        string glyphA = BuildStreamObject(6, "<<", "500 0 d0 /Pattern cs /P1 scn 0 0 500 700 re f");
        string outerPattern = BuildStreamObject(7, "<< /Type /Pattern /PatternType 1 /PaintType 1 /TilingType 1 /BBox [0 0 10 10] /XStep 10 /YStep 10 /Resources << /Pattern << /P2 8 0 R >> >>", nestedPaint);
        string nestedPattern = BuildStreamObject(8, "<< /Type /Pattern /PatternType 1 /PaintType 2 /TilingType 1 /BBox [0 0 10 10] /XStep 10 /YStep 10 /Resources << >>", "0 0 10 10 re f");
        byte[] pdf = BuildSingleStreamPdf("BT /FType3 18 Tf 20 100 Td (A) Tj ET", "<< /Font << /FType3 5 0 R >> >>", type3Font, glyphA, outerPattern, nestedPattern);

        AssertType3FallsBackWithoutNativeShapes(pdf);
    }

    [Fact]
    public void RenderPage_ProjectsNestedTilingPatternFromFormInsidePatternTile() {
        string type3Font = "5 0 obj\n<< /Type /Font /Subtype /Type3 /PaintType 1 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 6 0 R >> /Encoding << /Differences [65 /A] >> /FirstChar 65 /LastChar 65 /Widths [500] /Resources << /Pattern << /P1 7 0 R >> >> >>\nendobj";
        string glyphA = BuildStreamObject(6, "<<", "500 0 d0 /Pattern cs /P1 scn 0 0 500 700 re f");
        string outerPattern = BuildStreamObject(7, "<< /Type /Pattern /PatternType 1 /PaintType 1 /TilingType 1 /BBox [0 0 10 10] /XStep 10 /YStep 10 /Resources << /XObject << /Fm1 8 0 R >> >>", "/Fm1 Do");
        string form = BuildStreamObject(8, "<< /Type /XObject /Subtype /Form /BBox [0 0 10 10] /Resources << /Pattern << /P2 9 0 R >> >>", "/Pattern cs /P2 scn 0 0 10 10 re f");
        string nestedPattern = BuildStreamObject(9, "<< /Type /Pattern /PatternType 1 /PaintType 1 /TilingType 1 /BBox [0 0 10 10] /XStep 10 /YStep 10 /Resources << >>", "1 0 0 rg 0 0 10 10 re f");
        byte[] pdf = BuildSingleStreamPdf("BT /FType3 18 Tf 20 100 Td (A) Tj ET", "<< /Font << /FType3 5 0 R >> >>", type3Font, glyphA, outerPattern, form, nestedPattern);

        PdfPageRenderResult result = Assert.Single(PdfPageImageRenderer.RenderPages(pdf));
        OfficeRasterImage raster = OfficeDrawingRasterRenderer.Render(PdfPageImageRenderer.RenderPage(pdf));

        Assert.DoesNotContain(result.CapabilityDiagnostics, diagnostic => diagnostic.Code == PdfRenderCapabilities.Type3FontSubstitutionId);
        Assert.Equal(OfficeColor.Red, raster.GetPixel(24, 94));
    }

    [Fact]
    public void RenderPage_ProjectsNestedShadingPatternInsideType3PatternTile() {
        string type3Font = "5 0 obj\n<< /Type /Font /Subtype /Type3 /PaintType 1 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 6 0 R >> /Encoding << /Differences [65 /A] >> /FirstChar 65 /LastChar 65 /Widths [500] /Resources << /Pattern << /P1 7 0 R >> >> >>\nendobj";
        string glyphA = BuildStreamObject(6, "<<", "500 0 d0 /Pattern cs /P1 scn 0 0 500 700 re f");
        string outerPattern = BuildStreamObject(7, "<< /Type /Pattern /PatternType 1 /PaintType 1 /TilingType 1 /BBox [0 0 10 10] /XStep 10 /YStep 10 /Resources << /Pattern << /P2 8 0 R >> >>", "/Pattern cs /P2 scn 0 0 10 10 re f");
        string shadingPattern = "8 0 obj\n<< /Type /Pattern /PatternType 2 /Shading << /ShadingType 2 /ColorSpace /DeviceRGB /Coords [0 0 10 0] /Function << /FunctionType 2 /Domain [0 1] /C0 [1 0 0] /C1 [1 0 0] /N 1 >> /Extend [true true] >> >>\nendobj";
        byte[] pdf = BuildSingleStreamPdf("BT /FType3 18 Tf 20 100 Td (A) Tj ET", "<< /Font << /FType3 5 0 R >> >>", type3Font, glyphA, outerPattern, shadingPattern);

        PdfPageRenderResult result = Assert.Single(PdfPageImageRenderer.RenderPages(pdf));
        OfficeRasterImage raster = OfficeDrawingRasterRenderer.Render(PdfPageImageRenderer.RenderPage(pdf));

        Assert.DoesNotContain(result.CapabilityDiagnostics, diagnostic => diagnostic.Code == PdfRenderCapabilities.Type3FontSubstitutionId);
        Assert.Equal(OfficeColor.Red, raster.GetPixel(24, 94));
    }

    [Fact]
    public void RenderPage_FailsClosedWhenType3TilingPatternSelectsPatternFromNonPatternColorSpace() {
        string type3Font = "5 0 obj\n<< /Type /Font /Subtype /Type3 /PaintType 1 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 6 0 R >> /Encoding << /Differences [65 /A] >> /FirstChar 65 /LastChar 65 /Widths [500] /Resources << /Pattern << /P1 7 0 R >> >> >>\nendobj";
        string glyphA = BuildStreamObject(6, "<<", "500 0 d0 /Pattern cs /P1 scn 0 0 500 700 re f");
        string outerPattern = BuildStreamObject(7, "<< /Type /Pattern /PatternType 1 /PaintType 1 /TilingType 1 /BBox [0 0 10 10] /XStep 10 /YStep 10 /Resources << /Pattern << /P2 8 0 R >> >>", "/DeviceRGB cs /P2 scn 0 0 10 10 re f");
        string nestedPattern = BuildStreamObject(8, "<< /Type /Pattern /PatternType 1 /PaintType 1 /TilingType 1 /BBox [0 0 10 10] /XStep 10 /YStep 10 /Resources << >>", "1 0 0 rg 0 0 10 10 re f");
        byte[] pdf = BuildSingleStreamPdf("BT /FType3 18 Tf 20 100 Td (A) Tj ET", "<< /Font << /FType3 5 0 R >> >>", type3Font, glyphA, outerPattern, nestedPattern);

        AssertType3FallsBackWithoutNativeShapes(pdf);
    }

    [Fact]
    public void RenderPage_FailsClosedWhenUncoloredType3PatternTileSelectsNestedPattern() {
        string type3Font = "5 0 obj\n<< /Type /Font /Subtype /Type3 /PaintType 1 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 6 0 R >> /Encoding << /Differences [65 /A] >> /FirstChar 65 /LastChar 65 /Widths [500] /Resources << /ColorSpace << /PatternRgb [/Pattern /DeviceRGB] >> /Pattern << /P1 7 0 R >> >> >>\nendobj";
        string glyphA = BuildStreamObject(6, "<<", "500 0 d0 /PatternRgb cs 0 0 1 /P1 scn 0 0 500 700 re f");
        string outerPattern = BuildStreamObject(7, "<< /Type /Pattern /PatternType 1 /PaintType 2 /TilingType 1 /BBox [0 0 10 10] /XStep 10 /YStep 10 /Resources << /Pattern << /P2 8 0 R >> >>", "/Pattern cs /P2 scn 0 0 10 10 re f");
        string nestedPattern = BuildStreamObject(8, "<< /Type /Pattern /PatternType 1 /PaintType 1 /TilingType 1 /BBox [0 0 10 10] /XStep 10 /YStep 10 /Resources << >>", "1 0 0 rg 0 0 10 10 re f");
        byte[] pdf = BuildSingleStreamPdf("BT /FType3 18 Tf 20 100 Td (A) Tj ET", "<< /Font << /FType3 5 0 R >> >>", type3Font, glyphA, outerPattern, nestedPattern);

        AssertType3FallsBackWithoutNativeShapes(pdf);
    }

    [Fact]
    public void RenderPage_FailsClosedForRecursiveType3TilingPattern() {
        string type3Font = "5 0 obj\n<< /Type /Font /Subtype /Type3 /PaintType 1 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 6 0 R >> /Encoding << /Differences [65 /A] >> /FirstChar 65 /LastChar 65 /Widths [500] /Resources << /Pattern << /P1 7 0 R >> >> >>\nendobj";
        string glyphA = BuildStreamObject(6, "<<", "500 0 d0 /Pattern cs /P1 scn 0 0 500 700 re f");
        string recursivePattern = BuildStreamObject(7, "<< /Type /Pattern /PatternType 1 /PaintType 1 /TilingType 1 /BBox [0 0 10 10] /XStep 10 /YStep 10 /Resources << /Pattern << /P1 7 0 R >> >>", "/Pattern cs /P1 scn 0 0 10 10 re f");
        byte[] pdf = BuildSingleStreamPdf("BT /FType3 18 Tf 20 100 Td (A) Tj ET", "<< /Font << /FType3 5 0 R >> >>", type3Font, glyphA, recursivePattern);

        AssertType3FallsBackWithoutNativeShapes(pdf);
    }

    [Fact]
    public void RenderPage_FailsClosedForMutuallyRecursiveType3TilingPatterns() {
        string type3Font = "5 0 obj\n<< /Type /Font /Subtype /Type3 /PaintType 1 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 6 0 R >> /Encoding << /Differences [65 /A] >> /FirstChar 65 /LastChar 65 /Widths [500] /Resources << /Pattern << /P1 7 0 R >> >> >>\nendobj";
        string glyphA = BuildStreamObject(6, "<<", "500 0 d0 /Pattern cs /P1 scn 0 0 500 700 re f");
        string firstPattern = BuildStreamObject(7, "<< /Type /Pattern /PatternType 1 /PaintType 1 /TilingType 1 /BBox [0 0 10 10] /XStep 10 /YStep 10 /Resources << /Pattern << /P2 8 0 R >> >>", "/Pattern cs /P2 scn 0 0 10 10 re f");
        string secondPattern = BuildStreamObject(8, "<< /Type /Pattern /PatternType 1 /PaintType 1 /TilingType 1 /BBox [0 0 10 10] /XStep 10 /YStep 10 /Resources << /Pattern << /P1 7 0 R >> >>", "/Pattern cs /P1 scn 0 0 10 10 re f");
        byte[] pdf = BuildSingleStreamPdf("BT /FType3 18 Tf 20 100 Td (A) Tj ET", "<< /Font << /FType3 5 0 R >> >>", type3Font, glyphA, firstPattern, secondPattern);

        AssertType3FallsBackWithoutNativeShapes(pdf);
    }

    [Fact]
    public void RenderPage_BoundsDeeplyNestedType3TilingPatterns() {
        string type3Font = "5 0 obj\n<< /Type /Font /Subtype /Type3 /PaintType 1 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 6 0 R >> /Encoding << /Differences [65 /A] >> /FirstChar 65 /LastChar 65 /Widths [500] /Resources << /Pattern << /P1 7 0 R >> >> >>\nendobj";
        string glyphA = BuildStreamObject(6, "<<", "500 0 d0 /Pattern cs /P1 scn 0 0 500 700 re f");
        string firstPattern = BuildStreamObject(7, "<< /Type /Pattern /PatternType 1 /PaintType 1 /TilingType 1 /BBox [0 0 10 10] /XStep 10 /YStep 10 /Resources << /Pattern << /P2 8 0 R >> >>", "/Pattern cs /P2 scn 0 0 10 10 re f");
        string secondPattern = BuildStreamObject(8, "<< /Type /Pattern /PatternType 1 /PaintType 1 /TilingType 1 /BBox [0 0 10 10] /XStep 10 /YStep 10 /Resources << /Pattern << /P3 9 0 R >> >>", "/Pattern cs /P3 scn 0 0 10 10 re f");
        string thirdPattern = BuildStreamObject(9, "<< /Type /Pattern /PatternType 1 /PaintType 1 /TilingType 1 /BBox [0 0 10 10] /XStep 10 /YStep 10 /Resources << /Pattern << /P4 10 0 R >> >>", "/Pattern cs /P4 scn 0 0 10 10 re f");
        string fourthPattern = BuildStreamObject(10, "<< /Type /Pattern /PatternType 1 /PaintType 1 /TilingType 1 /BBox [0 0 10 10] /XStep 10 /YStep 10 /Resources << >>", "1 0 0 rg 0 0 10 10 re f");
        byte[] pdf = BuildSingleStreamPdf("BT /FType3 18 Tf 20 100 Td (A) Tj ET", "<< /Font << /FType3 5 0 R >> >>", type3Font, glyphA, firstPattern, secondPattern, thirdPattern, fourthPattern);
        PdfReadDocument document = PdfReadDocument.Open(pdf, new PdfLoadOptions {
            Limits = new PdfReadLimits { MaxContentNestingDepth = 2 }
        });

        OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() => document.Pages[0].ToDrawing());

        Assert.Equal(nameof(PdfReadLimits.MaxContentNestingDepth), exception.LimitName);
        Assert.Equal(2, exception.Limit);
    }

    [Fact]
    public void RenderPage_DoesNotCountUnusedPatternResourceFormsAsContentNesting() {
        string type3Font = "5 0 obj\n<< /Type /Font /Subtype /Type3 /PaintType 1 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 6 0 R >> /Encoding << /Differences [65 /A] >> /FirstChar 65 /LastChar 65 /Widths [500] /Resources << /Pattern << /P1 7 0 R >> >> >>\nendobj";
        string glyphA = BuildStreamObject(6, "<<", "500 0 d0 /Pattern cs /P1 scn 0 0 500 700 re f");
        string pattern = BuildStreamObject(7, "<< /Type /Pattern /PatternType 1 /PaintType 1 /TilingType 1 /BBox [0 0 10 10] /XStep 10 /YStep 10 /Resources << /XObject << /Unused 8 0 R >> >>", "1 0 0 rg 0 0 10 10 re f");
        string unusedForm = BuildStreamObject(8, "<< /Type /XObject /Subtype /Form /BBox [0 0 10 10] /Resources << >>", "0 0 10 10 re f");
        byte[] pdf = BuildSingleStreamPdf("BT /FType3 18 Tf 20 100 Td (A) Tj ET", "<< /Font << /FType3 5 0 R >> >>", type3Font, glyphA, pattern, unusedForm);
        var readOptions = new PdfLoadOptions {
            Limits = new PdfReadLimits { MaxContentNestingDepth = 2 }
        };

        PdfPageRenderResult result = Assert.Single(PdfPageImageRenderer.RenderPages(pdf, readOptions: readOptions));

        Assert.True(result.Succeeded);
        Assert.DoesNotContain(result.CapabilityDiagnostics, diagnostic => diagnostic.Code == PdfRenderCapabilities.Type3FontSubstitutionId);
    }

    [Fact]
    public void RenderPage_IncludesFormsAroundPatternsInContentNestingLimit() {
        string type3Font = "5 0 obj\n<< /Type /Font /Subtype /Type3 /PaintType 1 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 6 0 R >> /Encoding << /Differences [65 /A] >> /FirstChar 65 /LastChar 65 /Widths [500] /Resources << /Pattern << /P1 7 0 R >> >> >>\nendobj";
        string glyphA = BuildStreamObject(6, "<<", "500 0 d0 /Pattern cs /P1 scn 0 0 500 700 re f");
        string outerPattern = BuildStreamObject(7, "<< /Type /Pattern /PatternType 1 /PaintType 1 /TilingType 1 /BBox [0 0 10 10] /XStep 10 /YStep 10 /Resources << /XObject << /Fm1 8 0 R >> >>", "/Fm1 Do");
        string form = BuildStreamObject(8, "<< /Type /XObject /Subtype /Form /BBox [0 0 10 10] /Resources << /Pattern << /P2 9 0 R >> >>", "/Pattern cs /P2 scn 0 0 10 10 re f");
        string nestedPattern = BuildStreamObject(9, "<< /Type /Pattern /PatternType 1 /PaintType 1 /TilingType 1 /BBox [0 0 10 10] /XStep 10 /YStep 10 /Resources << >>", "1 0 0 rg 0 0 10 10 re f");
        byte[] pdf = BuildSingleStreamPdf("BT /FType3 18 Tf 20 100 Td (A) Tj ET", "<< /Font << /FType3 5 0 R >> >>", type3Font, glyphA, outerPattern, form, nestedPattern);
        PdfReadDocument document = PdfReadDocument.Open(pdf, new PdfLoadOptions {
            Limits = new PdfReadLimits { MaxContentNestingDepth = 3 }
        });

        OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() => document.Pages[0].ToDrawing());

        Assert.Equal(nameof(PdfReadLimits.MaxContentNestingDepth), exception.LimitName);
        Assert.Equal(3, exception.Limit);
    }

    [Fact]
    public void RenderPage_ProjectsTilingPatternPaintFromNestedFormInsideColoredType3GlyphProgram() {
        string type3Font = "5 0 obj\n<< /Type /Font /Subtype /Type3 /PaintType 1 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 6 0 R >> /Encoding << /Differences [65 /A] >> /FirstChar 65 /LastChar 65 /Widths [500] /Resources << /XObject << /Fm1 7 0 R >> >> >>\nendobj";
        string glyphA = BuildStreamObject(6, "<<", "500 0 d0 /Fm1 Do");
        string form = BuildStreamObject(7, "<< /Type /XObject /Subtype /Form /BBox [0 0 500 700] /Resources << /Pattern << /P1 8 0 R >> >>", "/Pattern cs /P1 scn 0 0 500 700 re f");
        string pattern = BuildStreamObject(8, "<< /Type /Pattern /PatternType 1 /PaintType 1 /TilingType 1 /BBox [0 0 10 10] /XStep 10 /YStep 10 /Resources << >>", "1 0 0 rg 0 0 10 10 re f");
        byte[] pdf = BuildSingleStreamPdf("BT /FType3 18 Tf 20 100 Td (A) Tj ET", "<< /Font << /FType3 5 0 R >> >>", type3Font, glyphA, form, pattern);

        PdfPageRenderResult result = Assert.Single(PdfPageImageRenderer.RenderPages(pdf));
        OfficeRasterImage raster = OfficeDrawingRasterRenderer.Render(PdfPageImageRenderer.RenderPage(pdf));

        Assert.DoesNotContain(result.CapabilityDiagnostics, diagnostic => diagnostic.Code == PdfRenderCapabilities.Type3FontSubstitutionId);
        Assert.Equal(OfficeColor.Red, raster.GetPixel(24, 94));
    }

    [Fact]
    public void RenderPage_FailsClosedWhenColoredType3GlyphProgramSelectsMissingPattern() {
        string type3Font = "5 0 obj\n<< /Type /Font /Subtype /Type3 /PaintType 1 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 6 0 R >> /Encoding << /Differences [65 /A] >> /FirstChar 65 /LastChar 65 /Widths [500] /Resources << /Pattern << >> >> >>\nendobj";
        string glyphA = BuildStreamObject(6, "<<", "500 0 d0 /Pattern cs /Missing scn 0 0 500 700 re f");
        byte[] pdf = BuildSingleStreamPdf("BT /FType3 18 Tf 20 100 Td (A) Tj ET", "<< /Font << /FType3 5 0 R >> >>", type3Font, glyphA);

        AssertType3FallsBackWithoutNativeShapes(pdf);
    }

    [Fact]
    public void RenderPage_FailsClosedWhenType3GlyphProgramSelectsUnsupportedColorSpace() {
        string type3Font = "5 0 obj\n<< /Type /Font /Subtype /Type3 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 6 0 R >> /Encoding << /Differences [65 /A] >> /FirstChar 65 /LastChar 65 /Widths [500] /Resources << >> >>\nendobj";
        string glyphA = BuildStreamObject(6, "<<", "500 0 d0 /Missing cs 1 sc 0 0 500 700 re f");
        byte[] pdf = BuildSingleStreamPdf("BT /FType3 18 Tf 20 100 Td (A) Tj ET", "<< /Font << /FType3 5 0 R >> >>", type3Font, glyphA);

        AssertType3FallsBackWithoutNativeShapes(pdf);
    }

    [Theory]
    [InlineData("")]
    [InlineData(" /Encoding 123")]
    [InlineData(" /Encoding << /Differences 123 >>")]
    public void RenderPage_FailsClosedForMalformedType3Encoding(string encodingClause) {
        string type3Font = "5 0 obj\n<< /Type /Font /Subtype /Type3 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 6 0 R >>" + encodingClause + " /FirstChar 65 /LastChar 65 /Widths [500] /Resources << >> >>\nendobj";
        string glyphA = BuildStreamObject(6, "<<", "500 0 d0 0 0 500 700 re f");
        byte[] pdf = BuildSingleStreamPdf("BT /FType3 18 Tf 20 100 Td (A) Tj ET", "<< /Font << /FType3 5 0 R >> >>", type3Font, glyphA);

        AssertType3FallsBackWithoutNativeShapes(pdf);
    }

    [Fact]
    public void RenderPage_FailsClosedForMissingType3GlyphGraphicsState() {
        string type3Font = "5 0 obj\n<< /Type /Font /Subtype /Type3 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 6 0 R >> /Encoding << /Differences [65 /A] >> /FirstChar 65 /LastChar 65 /Widths [500] /Resources << /ExtGState << >> >> >>\nendobj";
        string glyphA = BuildStreamObject(6, "<<", "500 0 d0 /Missing gs 0 0 500 700 re f");
        byte[] pdf = BuildSingleStreamPdf("BT /FType3 18 Tf 20 100 Td (A) Tj ET", "<< /Font << /FType3 5 0 R >> >>", type3Font, glyphA);

        AssertType3FallsBackWithoutNativeShapes(pdf);
    }

    [Fact]
    public void RenderPages_DoesNotDiagnoseMalformedType3FontInsideHiddenOptionalContent() {
        PdfPageRenderResult result = Assert.Single(PdfPageImageRenderer.RenderPages(BuildHiddenOptionalContentType3Pdf(includeEncoding: false)));

        Assert.DoesNotContain(result.CapabilityDiagnostics, diagnostic => diagnostic.Code == PdfRenderCapabilities.Type3FontSubstitutionId);
    }

    [Fact]
    public void RenderPages_DiagnosesUnsupportedType3GlyphInsideTilingPattern() {
        string pattern = BuildStreamObject(5, "<< /Type /Pattern /PatternType 1 /PaintType 1 /TilingType 1 /BBox [0 0 10 10] /XStep 10 /YStep 10 /Resources << /Font << /FType3 6 0 R >> >>", "BT /FType3 8 Tf (B) Tj ET");
        string type3Font = "6 0 obj\n<< /Type /Font /Subtype /Type3 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 7 0 R >> /Encoding << /Differences [65 /A /B] >> /FirstChar 65 /LastChar 66 /Widths [500 500] /Resources << >> >>\nendobj";
        string glyphA = BuildStreamObject(7, "<<", "500 0 d0 0 0 500 700 re f");
        byte[] pdf = BuildSingleStreamPdf("/Pattern cs /P1 scn 0 0 20 20 re f", "<< /Pattern << /P1 5 0 R >> >>", pattern, type3Font, glyphA);

        PdfPageRenderResult result = Assert.Single(PdfPageImageRenderer.RenderPages(pdf));

        Assert.Contains(result.CapabilityDiagnostics, diagnostic => diagnostic.Code == PdfRenderCapabilities.Type3FontSubstitutionId && diagnostic.Subject == "FType3");
    }

    [Fact]
    public void RenderPage_DoesNotChargeType3BudgetForUnusedTilingPattern() {
        string pattern = BuildStreamObject(5, "<< /Type /Pattern /PatternType 1 /PaintType 1 /TilingType 1 /BBox [0 0 10 10] /XStep 10 /YStep 10 /Resources << /Font << /FType3 6 0 R >> >>", "BT /FType3 8 Tf (AA) Tj ET");
        string type3Font = "6 0 obj\n<< /Type /Font /Subtype /Type3 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 7 0 R >> /Encoding << /Differences [65 /A] >> /FirstChar 65 /LastChar 65 /Widths [500] /Resources << >> >>\nendobj";
        string glyphA = BuildStreamObject(7, "<<", "500 0 d0 0 0 500 700 re f");
        byte[] pdf = BuildSingleStreamPdf("0 0 20 20 re f", "<< /Pattern << /P1 5 0 R >> >>", pattern, type3Font, glyphA);
        PdfReadDocument document = PdfReadDocument.Open(pdf, new PdfLoadOptions {
            Limits = new PdfReadLimits { MaxType3GlyphInvocationsPerPage = 1 }
        });

        OfficeDrawing drawing = document.Pages[0].ToDrawing();

        Assert.Contains(drawing.Elements, element => element is OfficeDrawingShape);
    }

    [Fact]
    public void RenderPage_ProjectsType3RasterGlyphInsideTilingPattern() {
        string pattern = BuildStreamObject(5, "<< /Type /Pattern /PatternType 1 /PaintType 1 /TilingType 1 /BBox [0 0 10 10] /XStep 10 /YStep 10 /Resources << /Font << /FType3 6 0 R >> >>", "BT /FType3 8 Tf 1 1 Td (A) Tj ET");
        string type3Font = "6 0 obj\n<< /Type /Font /Subtype /Type3 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 7 0 R >> /Encoding << /Differences [65 /A] >> /FirstChar 65 /LastChar 65 /Widths [500] /Resources << /XObject << /Im1 8 0 R >> >> >>\nendobj";
        string glyphA = BuildStreamObject(7, "<<", "500 0 d0 q 500 0 0 700 0 0 cm /Im1 Do Q");
        string image = BuildStreamObject(8, "<< /Type /XObject /Subtype /Image /Width 1 /Height 1 /ColorSpace /DeviceGray /BitsPerComponent 8", "x");
        byte[] pdf = BuildSingleStreamPdf("/Pattern cs /P1 scn 0 0 20 20 re f", "<< /Pattern << /P1 5 0 R >> >>", pattern, type3Font, glyphA, image);

        PdfPageRenderResult result = Assert.Single(PdfPageImageRenderer.RenderPages(pdf));
        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);
        OfficeDrawingGroup group = Assert.Single(drawing.Elements.OfType<OfficeDrawingGroup>());
        OfficeDrawingTilingPattern projectedPattern = Assert.Single(group.Drawing.Elements.OfType<OfficeDrawingTilingPattern>());

        Assert.Single(projectedPattern.Tile.Images);
        Assert.DoesNotContain(result.CapabilityDiagnostics, diagnostic => diagnostic.Code == PdfRenderCapabilities.Type3FontSubstitutionId);
    }

    [Fact]
    public void RenderPage_ProjectsType3TransparencyGroupInsideTilingPattern() {
        string pattern = BuildStreamObject(5, "<< /Type /Pattern /PatternType 1 /PaintType 1 /TilingType 1 /BBox [0 0 10 10] /XStep 10 /YStep 10 /Resources << /Font << /FType3 6 0 R >> >>", "BT /FType3 8 Tf 1 8 Td (A) Tj ET");
        string type3Font = "6 0 obj\n<< /Type /Font /Subtype /Type3 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 7 0 R >> /Encoding << /Differences [65 /A] >> /FirstChar 65 /LastChar 65 /Widths [500] /Resources << /XObject << /Fm1 8 0 R >> >> >>\nendobj";
        string glyphA = BuildStreamObject(7, "<<", "500 0 d0 /Fm1 Do");
        string groupForm = BuildStreamObject(8, "<< /Type /XObject /Subtype /Form /BBox [0 0 500 700] /Group << /Type /Group /S /Transparency /I true /CS /DeviceRGB >> /Resources << >>", "0 0 500 700 re f");
        byte[] pdf = BuildSingleStreamPdf("/Pattern cs /P1 scn 0 0 20 20 re f", "<< /Pattern << /P1 5 0 R >> >>", pattern, type3Font, glyphA, groupForm);

        PdfPageRenderResult result = Assert.Single(PdfPageImageRenderer.RenderPages(pdf));
        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);
        OfficeDrawingGroup group = Assert.Single(drawing.Elements.OfType<OfficeDrawingGroup>());
        OfficeDrawingTilingPattern projectedPattern = Assert.Single(group.Drawing.Elements.OfType<OfficeDrawingTilingPattern>());

        Assert.Single(projectedPattern.Tile.Elements.OfType<OfficeDrawingEffectGroup>());
        Assert.DoesNotContain(result.CapabilityDiagnostics, diagnostic => diagnostic.Code == PdfRenderCapabilities.Type3FontSubstitutionId);
    }

    [Fact]
    public void RenderPage_InheritsPatternTileBlendEffectAroundType3Glyph() {
        string pattern = BuildStreamObject(5, "<< /Type /Pattern /PatternType 1 /PaintType 1 /TilingType 1 /BBox [0 0 10 10] /XStep 10 /YStep 10 /Resources << /ExtGState << /GS1 6 0 R >> /Font << /FType3 7 0 R >> >>", "/GS1 gs BT /FType3 8 Tf 1 1 Td (A) Tj ET");
        string graphicsState = "6 0 obj\n<< /Type /ExtGState /BM /Multiply >>\nendobj";
        string type3Font = "7 0 obj\n<< /Type /Font /Subtype /Type3 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 8 0 R >> /Encoding << /Differences [65 /A] >> /FirstChar 65 /LastChar 65 /Widths [500] /Resources << >> >>\nendobj";
        string glyphA = BuildStreamObject(8, "<<", "500 0 d0 0 0 500 700 re f");
        byte[] pdf = BuildSingleStreamPdf("/Pattern cs /P1 scn 0 0 20 20 re f", "<< /Pattern << /P1 5 0 R >> >>", pattern, graphicsState, type3Font, glyphA);

        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);
        OfficeDrawingGroup group = Assert.Single(drawing.Elements.OfType<OfficeDrawingGroup>());
        OfficeDrawingTilingPattern projectedPattern = Assert.Single(group.Drawing.Elements.OfType<OfficeDrawingTilingPattern>());
        OfficeDrawingEffectGroup effect = Assert.Single(projectedPattern.Tile.Elements.OfType<OfficeDrawingEffectGroup>());

        Assert.Equal(OfficeBlendMode.Multiply, effect.BlendMode);
    }

    [Fact]
    public void RenderPages_DiagnosesUnsupportedType3GlyphInsideSoftMaskGroup() {
        string graphicsState = "5 0 obj\n<< /Type /ExtGState /SMask << /S /Alpha /G 6 0 R >> >>\nendobj";
        string softMask = BuildStreamObject(6, "<< /Type /XObject /Subtype /Form /BBox [0 0 20 20] /Group << /Type /Group /S /Transparency >> /Resources << /Font << /FType3 7 0 R >> >>", "BT /FType3 8 Tf (B) Tj ET");
        string type3Font = "7 0 obj\n<< /Type /Font /Subtype /Type3 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 8 0 R >> /Encoding << /Differences [65 /A /B] >> /FirstChar 65 /LastChar 66 /Widths [500 500] /Resources << >> >>\nendobj";
        string glyphA = BuildStreamObject(8, "<<", "500 0 d0 0 0 500 700 re f");
        byte[] pdf = BuildSingleStreamPdf("/GS1 gs 0 0 20 20 re f", "<< /ExtGState << /GS1 5 0 R >> >>", graphicsState, softMask, type3Font, glyphA);

        PdfPageRenderResult result = Assert.Single(PdfPageImageRenderer.RenderPages(pdf));

        Assert.Contains(result.CapabilityDiagnostics, diagnostic => diagnostic.Code == PdfRenderCapabilities.Type3FontSubstitutionId && diagnostic.Subject == "FType3");
    }

    [Fact]
    public void RenderPage_ProjectsType3RasterGlyphInsideSoftMaskGroup() {
        string graphicsState = "5 0 obj\n<< /Type /ExtGState /SMask << /S /Alpha /G 6 0 R >> >>\nendobj";
        string softMask = BuildStreamObject(6, "<< /Type /XObject /Subtype /Form /BBox [0 0 20 20] /Group << /Type /Group /S /Transparency >> /Resources << /Font << /FType3 7 0 R >> >>", "BT /FType3 18 Tf 1 1 Td (A) Tj ET");
        string type3Font = "7 0 obj\n<< /Type /Font /Subtype /Type3 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 8 0 R >> /Encoding << /Differences [65 /A] >> /FirstChar 65 /LastChar 65 /Widths [500] /Resources << /XObject << /Im1 9 0 R >> >> >>\nendobj";
        string glyphA = BuildStreamObject(8, "<<", "500 0 d0 q 500 0 0 700 0 0 cm /Im1 Do Q");
        string image = BuildStreamObject(9, "<< /Type /XObject /Subtype /Image /Width 1 /Height 1 /ColorSpace /DeviceGray /BitsPerComponent 8", "x");
        byte[] pdf = BuildSingleStreamPdf("/GS1 gs 1 0 0 rg 0 0 20 20 re f", "<< /ExtGState << /GS1 5 0 R >> >>", graphicsState, softMask, type3Font, glyphA, image);

        PdfPageRenderResult result = Assert.Single(PdfPageImageRenderer.RenderPages(pdf));
        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);
        OfficeDrawingEffectGroup effect = Assert.Single(drawing.Elements.OfType<OfficeDrawingEffectGroup>());

        Assert.NotNull(effect.SoftMask);
        Assert.Single(effect.SoftMask!.Drawing.Images);
        Assert.DoesNotContain(result.CapabilityDiagnostics, diagnostic => diagnostic.Code == PdfRenderCapabilities.Type3FontSubstitutionId);
    }

    [Fact]
    public void RenderPage_ProjectsType3TransparencyGroupInsideSoftMaskGroup() {
        string graphicsState = "5 0 obj\n<< /Type /ExtGState /SMask << /S /Alpha /G 6 0 R >> >>\nendobj";
        string softMask = BuildStreamObject(6, "<< /Type /XObject /Subtype /Form /BBox [0 0 20 20] /Group << /Type /Group /S /Transparency >> /Resources << /Font << /FType3 7 0 R >> >>", "BT /FType3 18 Tf 1 10 Td (A) Tj ET");
        string type3Font = "7 0 obj\n<< /Type /Font /Subtype /Type3 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 8 0 R >> /Encoding << /Differences [65 /A] >> /FirstChar 65 /LastChar 65 /Widths [500] /Resources << /XObject << /Fm1 9 0 R >> >> >>\nendobj";
        string glyphA = BuildStreamObject(8, "<<", "500 0 d0 /Fm1 Do");
        string groupForm = BuildStreamObject(9, "<< /Type /XObject /Subtype /Form /BBox [0 0 500 700] /Group << /Type /Group /S /Transparency /I true /CS /DeviceRGB >> /Resources << >>", "0 0 500 700 re f");
        byte[] pdf = BuildSingleStreamPdf("/GS1 gs 0 0 20 20 re f", "<< /ExtGState << /GS1 5 0 R >> >>", graphicsState, softMask, type3Font, glyphA, groupForm);

        PdfPageRenderResult result = Assert.Single(PdfPageImageRenderer.RenderPages(pdf));
        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);
        OfficeDrawingEffectGroup outer = Assert.Single(drawing.Elements.OfType<OfficeDrawingEffectGroup>());

        Assert.Single(outer.SoftMask!.Drawing.Elements.OfType<OfficeDrawingEffectGroup>());
        Assert.DoesNotContain(result.CapabilityDiagnostics, diagnostic => diagnostic.Code == PdfRenderCapabilities.Type3FontSubstitutionId);
    }

    [Fact]
    public void RenderPage_InheritsSoftMaskGroupBlendEffectAroundType3Glyph() {
        string graphicsState = "5 0 obj\n<< /Type /ExtGState /SMask << /S /Alpha /G 6 0 R >> >>\nendobj";
        string softMask = BuildStreamObject(6, "<< /Type /XObject /Subtype /Form /BBox [0 0 20 20] /Group << /Type /Group /S /Transparency >> /Resources << /ExtGState << /Blend 7 0 R >> /Font << /FType3 8 0 R >> >>", "/Blend gs BT /FType3 18 Tf 1 1 Td (A) Tj ET");
        string blendState = "7 0 obj\n<< /Type /ExtGState /BM /Screen >>\nendobj";
        string type3Font = "8 0 obj\n<< /Type /Font /Subtype /Type3 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 9 0 R >> /Encoding << /Differences [65 /A] >> /FirstChar 65 /LastChar 65 /Widths [500] /Resources << >> >>\nendobj";
        string glyphA = BuildStreamObject(9, "<<", "500 0 d0 0 0 500 700 re f");
        byte[] pdf = BuildSingleStreamPdf("/GS1 gs 0 0 20 20 re f", "<< /ExtGState << /GS1 5 0 R >> >>", graphicsState, softMask, blendState, type3Font, glyphA);

        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);
        OfficeDrawingEffectGroup outer = Assert.Single(drawing.Elements.OfType<OfficeDrawingEffectGroup>());
        OfficeDrawingEffectGroup nested = Assert.Single(outer.SoftMask!.Drawing.Elements.OfType<OfficeDrawingEffectGroup>());

        Assert.Equal(OfficeBlendMode.Screen, nested.BlendMode);
    }

    [Fact]
    public void RenderPage_PreservesTextOrderBeforeEffectAcrossDeepSoftMaskForms() {
        string graphicsState = "5 0 obj\n<< /Type /ExtGState /SMask << /S /Alpha /G 6 0 R >> >>\nendobj";
        string softMask = BuildStreamObject(6, "<< /Type /XObject /Subtype /Form /BBox [0 0 20 20] /Group << /Type /Group /S /Transparency >> /Resources << /XObject << /Fm1 7 0 R >> >>", "/Fm1 Do");
        string form1 = BuildStreamObject(7, "<< /Type /XObject /Subtype /Form /BBox [0 0 20 20] /Resources << /XObject << /Fm2 8 0 R >> >>", "/Fm2 Do");
        string form2 = BuildStreamObject(8, "<< /Type /XObject /Subtype /Form /BBox [0 0 20 20] /Resources << /ExtGState << /Blend 9 0 R >> /Font << /F1 10 0 R >> >>", "BT /F1 8 Tf 1 10 Td (Before) Tj ET /Blend gs 0 0 5 5 re f");
        string blendState = "9 0 obj\n<< /Type /ExtGState /BM /Screen >>\nendobj";
        string font = "10 0 obj\n<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>\nendobj";
        byte[] pdf = BuildSingleStreamPdf("/GS1 gs 0 0 20 20 re f", "<< /ExtGState << /GS1 5 0 R >> >>", graphicsState, softMask, form1, form2, blendState, font);

        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);
        OfficeDrawingEffectGroup outer = Assert.Single(drawing.Elements.OfType<OfficeDrawingEffectGroup>());
        OfficeDrawing maskDrawing = outer.SoftMask!.Drawing;
        Assert.Collection(
            maskDrawing.Elements,
            first => {
                OfficeDrawingGroup clippedText = Assert.IsType<OfficeDrawingGroup>(first);
                Assert.Equal("Before", Assert.Single(clippedText.Drawing.Elements.OfType<OfficeDrawingText>()).Text);
            },
            second => {
                OfficeDrawingEffectGroup effect = Assert.IsType<OfficeDrawingEffectGroup>(second);
                Assert.Equal(OfficeBlendMode.Screen, effect.BlendMode);
                OfficeDrawingGroup clippedShape = Assert.Single(effect.Drawing.Elements.OfType<OfficeDrawingGroup>());
                Assert.Single(clippedShape.Drawing.Elements.OfType<OfficeDrawingShape>());
                Assert.Empty(effect.Drawing.Elements.OfType<OfficeDrawingText>());
                Assert.Empty(clippedShape.Drawing.Elements.OfType<OfficeDrawingText>());
            });
    }

    [Fact]
    public void RenderPages_DiagnosesUnsupportedType3GlyphInsideAnnotationAppearance() {
        string annotation = "5 0 obj\n<< /Type /Annot /Subtype /Stamp /Rect [20 20 80 80] /AP << /N 6 0 R >> >>\nendobj";
        string appearance = BuildStreamObject(6, "<< /Type /XObject /Subtype /Form /BBox [0 0 60 60] /Resources << /Font << /FType3 7 0 R >> >>", "BT /FType3 18 Tf (B) Tj ET");
        string type3Font = "7 0 obj\n<< /Type /Font /Subtype /Type3 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 8 0 R >> /Encoding << /Differences [65 /A /B] >> /FirstChar 65 /LastChar 66 /Widths [500 500] /Resources << >> >>\nendobj";
        string glyphA = BuildStreamObject(8, "<<", "500 0 d0 0 0 500 700 re f");
        byte[] pdf = BuildSingleStreamPdfWithPageEntries("", "<< >>", "/Annots [5 0 R]", annotation, appearance, type3Font, glyphA);

        PdfPageRenderResult result = Assert.Single(PdfPageImageRenderer.RenderPages(pdf));

        Assert.Contains(result.CapabilityDiagnostics, diagnostic => diagnostic.Code == PdfRenderCapabilities.Type3FontSubstitutionId && diagnostic.Subject == "FType3");
    }

    [Fact]
    public void RenderPage_ProjectsType3TransparencyGroupInsideAnnotationAppearance() {
        string annotation = "5 0 obj\n<< /Type /Annot /Subtype /Stamp /Rect [20 20 80 80] /AP << /N 6 0 R >> >>\nendobj";
        string appearance = BuildStreamObject(6, "<< /Type /XObject /Subtype /Form /BBox [0 0 60 60] /Resources << /Font << /FType3 7 0 R >> >>", "BT /FType3 18 Tf 1 10 Td (A) Tj ET");
        string type3Font = "7 0 obj\n<< /Type /Font /Subtype /Type3 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 8 0 R >> /Encoding << /Differences [65 /A] >> /FirstChar 65 /LastChar 65 /Widths [500] /Resources << /XObject << /Fm1 9 0 R >> >> >>\nendobj";
        string glyphA = BuildStreamObject(8, "<<", "500 0 d0 /Fm1 Do");
        string groupForm = BuildStreamObject(9, "<< /Type /XObject /Subtype /Form /BBox [0 0 500 700] /Group << /Type /Group /S /Transparency /I true /CS /DeviceRGB >> /Resources << >>", "0 0 500 700 re f");
        byte[] pdf = BuildSingleStreamPdfWithPageEntries("", "<< >>", "/Annots [5 0 R]", annotation, appearance, type3Font, glyphA, groupForm);

        PdfPageRenderResult result = Assert.Single(PdfPageImageRenderer.RenderPages(pdf));
        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);

        Assert.Single(drawing.Elements.OfType<OfficeDrawingEffectGroup>());
        Assert.DoesNotContain(result.CapabilityDiagnostics, diagnostic => diagnostic.Code == PdfRenderCapabilities.Type3FontSubstitutionId);
    }

    [Fact]
    public void RenderPage_InheritsAnnotationAppearanceBlendEffectAroundType3Glyph() {
        string annotation = "5 0 obj\n<< /Type /Annot /Subtype /Stamp /Rect [20 20 80 80] /AP << /N 6 0 R >> >>\nendobj";
        string appearance = BuildStreamObject(6, "<< /Type /XObject /Subtype /Form /BBox [0 0 60 60] /Resources << /ExtGState << /GS1 7 0 R >> /Font << /FType3 8 0 R >> >>", "/GS1 gs BT /FType3 18 Tf (A) Tj ET");
        string graphicsState = "7 0 obj\n<< /Type /ExtGState /BM /Darken >>\nendobj";
        string type3Font = "8 0 obj\n<< /Type /Font /Subtype /Type3 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 9 0 R >> /Encoding << /Differences [65 /A] >> /FirstChar 65 /LastChar 65 /Widths [500] /Resources << >> >>\nendobj";
        string glyphA = BuildStreamObject(9, "<<", "500 0 d0 0 0 500 700 re f");
        byte[] pdf = BuildSingleStreamPdfWithPageEntries("", "<< >>", "/Annots [5 0 R]", annotation, appearance, graphicsState, type3Font, glyphA);

        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);
        OfficeDrawingEffectGroup effect = Assert.Single(drawing.Elements.OfType<OfficeDrawingEffectGroup>());

        Assert.Equal(OfficeBlendMode.Darken, effect.BlendMode);
    }

    [Fact]
    public void RenderPages_ReportsEmbeddedCffSubstitutionWithSpecificDiagnostic() {
        string font = "5 0 obj\n<< /Type /Font /Subtype /Type1 /BaseFont /ABCDEF+FixtureCff /FirstChar 65 /LastChar 65 /Widths [500] /FontDescriptor 6 0 R >>\nendobj";
        string descriptor = "6 0 obj\n<< /Type /FontDescriptor /FontName /ABCDEF+FixtureCff /Flags 4 /FontBBox [0 0 500 700] /ItalicAngle 0 /Ascent 700 /Descent -200 /CapHeight 700 /StemV 80 /FontFile3 7 0 R >>\nendobj";
        string cff = BuildStreamObject(7, "<< /Subtype /Type1C", "bounded-cff-fixture");
        byte[] pdf = BuildSingleStreamPdf("BT /FCff 18 Tf 20 100 Td (A) Tj ET", "<< /Font << /FCff 5 0 R >> >>", font, descriptor, cff);

        PdfPageRenderResult result = Assert.Single(PdfPageImageRenderer.RenderPages(pdf));

        Assert.Contains(result.CapabilityDiagnostics, diagnostic => diagnostic.Code == PdfRenderCapabilities.CffFontSubstitutionId && diagnostic.Subject == "FCff");
        Assert.DoesNotContain(result.CapabilityDiagnostics, diagnostic => diagnostic.Code == PdfRenderCapabilities.FontSubstitutionId && diagnostic.Subject == "FCff");
    }

    [Fact]
    public void RenderPage_AppliesImageXObjectExtGStateOpacity() {
        byte[] pdf = BuildSingleStreamPdfWithBinaryImageXObject(
            CompressWithDeflate(new byte[] { 0, 255, 255, 0 }),
            imageWidth: 1,
            extraResourceEntries: " /ExtGState << /GS1 6 0 R >>",
            contentStream: """
                /GS1 gs
                q
                20 0 0 20 40 80 cm
                /Im1 Do
                Q
                """,
            extraObjects: new[] { "6 0 obj\n<< /Type /ExtGState /ca 0.5 >>\nendobj" });

        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);
        byte[] renderedPng = PdfPageImageRenderer.RenderPageAsPng(pdf);

        var image = Assert.Single(drawing.Images);
        Assert.Equal(0.5D, image.Opacity, 3);
        Assert.True(OfficePngReader.TryDecode(renderedPng, out OfficeRasterImage? rendered));
        Assert.NotNull(rendered);
        OfficeColor blended = rendered!.GetPixel(50, 110);
        // Half-opaque SWOP red (237, 28, 36) over white.
        Assert.InRange(blended.R, 245, 247);
        Assert.InRange(blended.G, 140, 143);
        Assert.InRange(blended.B, 144, 147);
    }

    [Fact]
    public void RenderPage_ProjectsExtGStateBlendModeThroughSharedEffectGroup() {
        byte[] pdf = BuildSingleStreamPdf(
            """
            0.94 0.5 0.13 rg
            40 80 80 60 re f
            /GS1 gs
            0.25 0.5 1 rg
            40 80 80 60 re f
            """,
            "<< /ExtGState << /GS1 5 0 R >> >>",
            "5 0 obj\n<< /Type /ExtGState /BM /Multiply >>\nendobj");

        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);
        OfficeDrawingEffectGroup effect = Assert.Single(drawing.Elements.OfType<OfficeDrawingEffectGroup>());
        OfficeColor pixel = OfficeDrawingRasterRenderer.Render(drawing).GetPixel(60, 90);

        Assert.Equal(OfficeBlendMode.Multiply, effect.BlendMode);
        Assert.InRange(pixel.R, (byte)59, (byte)61);
        Assert.InRange(pixel.G, (byte)63, (byte)65);
        Assert.InRange(pixel.B, (byte)32, (byte)34);
        Assert.Equal((byte)255, pixel.A);
    }

    /// <summary>Content that blends with the paper is drawn as an isolated page group (ISO 32000-1, 11.4.7).</summary>
    private static OfficeDrawing BlendedPageContent(OfficeDrawing page) {
        OfficeDrawingEffectGroup group = Assert.Single(page.Elements.OfType<OfficeDrawingEffectGroup>());
        Assert.Equal(OfficeBlendMode.Normal, group.BlendMode);
        return group.Drawing;
    }

    [Fact]
    public void RenderPage_SelectsFirstSupportedBlendModeFromFallbackArray() {
        byte[] pdf = BuildSingleStreamPdf(
            "/GS1 gs\n0 0 1 rg\n20 20 40 40 re f",
            "<< /ExtGState << /GS1 5 0 R >> >>",
            "5 0 obj\n<< /Type /ExtGState /BM [/UnknownVendorMode /Screen] >>\nendobj");

        OfficeDrawing drawing = BlendedPageContent(PdfPageImageRenderer.RenderPage(pdf));
        OfficeDrawingEffectGroup effect = Assert.Single(drawing.Elements.OfType<OfficeDrawingEffectGroup>());
        PdfPageRenderResult result = Assert.Single(PdfPageImageRenderer.RenderPages(pdf));

        Assert.Equal(OfficeBlendMode.Screen, effect.BlendMode);
        Assert.DoesNotContain(result.CapabilityDiagnostics, diagnostic => diagnostic.Code == PdfRenderCapabilities.UnsupportedBlendModeId);
    }

    [Fact]
    public void RenderPage_ProjectsExtGStateFormSoftMaskThroughSharedDrawing() {
        string maskContent = "1 g\n0 0 120 200 re f";
        byte[] pdf = BuildSingleStreamPdf(
            """
            /GS1 gs
            1 0 0 rg
            0 0 240 200 re f
            """,
            "<< /ExtGState << /GS1 5 0 R >> >>",
            "5 0 obj\n<< /Type /ExtGState /SMask 6 0 R >>\nendobj",
            "6 0 obj\n<< /S /Alpha /G 7 0 R >>\nendobj",
            BuildStreamObject(7, "<< /Type /XObject /Subtype /Form /BBox [0 0 240 200] /Group << /Type /Group /S /Transparency /CS /DeviceGray >> /Resources << >>", maskContent));

        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);
        OfficeDrawingEffectGroup effect = Assert.Single(drawing.Elements.OfType<OfficeDrawingEffectGroup>());
        OfficeRasterImage raster = OfficeDrawingRasterRenderer.Render(drawing);

        Assert.NotNull(effect.SoftMask);
        Assert.Equal(OfficeSoftMaskMode.Alpha, effect.SoftMask!.Mode);
        Assert.Equal(OfficeColor.Red, raster.GetPixel(60, 100));
        Assert.Equal(OfficeColor.Transparent, raster.GetPixel(180, 100));
    }

    [Theory]
    [InlineData("[1]")]
    [InlineData("/Invalid")]
    [InlineData("[0 0 0]")]
    public void RenderPage_IgnoresBackdropColorForAlphaSoftMask(string backdrop) {
        byte[] pdf = BuildSingleStreamPdf(
            "/GS1 gs\n1 0 0 rg\n0 0 240 200 re f",
            "<< /ExtGState << /GS1 5 0 R >> >>",
            "5 0 obj\n<< /Type /ExtGState /SMask 6 0 R >>\nendobj",
            "6 0 obj\n<< /S /Alpha /BC " + backdrop + " /G 7 0 R >>\nendobj",
            BuildStreamObject(
                7,
                "<< /Type /XObject /Subtype /Form /BBox [0 0 240 200] /Group << /Type /Group /S /Transparency /CS /DeviceGray >> /Resources << >>",
                "1 g\n0 0 120 200 re f"));

        OfficeRasterImage raster = OfficeDrawingRasterRenderer.Render(PdfPageImageRenderer.RenderPage(pdf));

        Assert.Equal(OfficeColor.Red, raster.GetPixel(60, 100));
        Assert.Equal(OfficeColor.Transparent, raster.GetPixel(180, 100));
    }

    [Fact]
    public void RenderPage_PreservesFractionalLuminositySoftMaskBackdrop() {
        byte[] pdf = BuildSingleStreamPdf(
            "/GS1 gs\n1 0 0 rg\n0 0 240 200 re f",
            "<< /ExtGState << /GS1 5 0 R >> >>",
            "5 0 obj\n<< /Type /ExtGState /SMask 6 0 R >>\nendobj",
            "6 0 obj\n<< /S /Luminosity /BC [0.5] /G 7 0 R >>\nendobj",
            BuildStreamObject(
                7,
                "<< /Type /XObject /Subtype /Form /BBox [0 0 240 200] /Group << /Type /Group /S /Transparency /CS /DeviceGray >> /Resources << >>",
                string.Empty));

        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);
        OfficeDrawingEffectGroup effect = Assert.Single(drawing.Elements.OfType<OfficeDrawingEffectGroup>());

        Assert.NotNull(effect.SoftMask);
        Assert.Equal(OfficeColor.FromRgb(128, 128, 128), effect.SoftMask!.BackdropColor);
    }

    [Fact]
    public void RenderPage_ProjectsColoredTilingPatternThroughSharedVectorPattern() {
        byte[] pdf = BuildSingleStreamPdf(
            """
            /Pattern cs
            /P1 scn
            20 40 100 80 re f
            """,
            "<< /Pattern << /P1 5 0 R >> >>",
            BuildStreamObject(
                5,
                "<< /Type /Pattern /PatternType 1 /PaintType 1 /TilingType 1 /BBox [0 0 10 10] /XStep 20 /YStep 20 /Matrix [1 0 0 1 0 0] /Resources << >>",
                "1 0 0 rg\n0 0 10 10 re f"));

        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);
        OfficeRasterImage raster = OfficeDrawingRasterRenderer.Render(drawing);
        PdfPageRenderResult result = Assert.Single(PdfPageImageRenderer.RenderPages(pdf));

        Assert.Equal(OfficeColor.Red, raster.GetPixel(25, 155));
        Assert.Equal(OfficeColor.Transparent, raster.GetPixel(35, 155));
        Assert.DoesNotContain(result.CapabilityDiagnostics, diagnostic => diagnostic.Code == PdfRenderCapabilities.TilingPatternId);
    }

    [Fact]
    public void RenderPage_ProjectsBasicUncoloredTilingPatternWithPaintTint() {
        byte[] pdf = BuildSingleStreamPdf(
            "/Pattern cs\n0 1 0 /P1 scn\n20 40 100 80 re f",
            "<< /Pattern << /P1 5 0 R >> >>",
            BuildStreamObject(
                5,
                "<< /Type /Pattern /PatternType 1 /PaintType 2 /TilingType 1 /BBox [0 0 10 10] /XStep 20 /YStep 20 /Resources << >>",
                "0 g\n0 0 10 10 re f"));

        OfficeRasterImage raster = OfficeDrawingRasterRenderer.Render(PdfPageImageRenderer.RenderPage(pdf));

        Assert.Equal(OfficeColor.FromRgb(0, 255, 0), raster.GetPixel(25, 155));
        Assert.Equal(OfficeColor.Transparent, raster.GetPixel(35, 155));
    }

    [Fact]
    public void RenderPage_TintsTextInsideUncoloredTilingPattern() {
        byte[] pdf = BuildSingleStreamPdf(
            "/Pattern cs\n0 1 0 /P1 scn\n20 40 100 80 re f",
            "<< /Pattern << /P1 5 0 R >> >>",
            BuildStreamObject(
                5,
                "<< /Type /Pattern /PatternType 1 /PaintType 2 /TilingType 1 /BBox [0 0 20 20] /XStep 30 /YStep 30 /Resources << /Font << /F1 6 0 R >> >>",
                "0 g\nBT /F1 8 Tf 1 0 0 1 2 12 Tm (X) Tj ET"),
            "6 0 obj\n<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>\nendobj");

        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);
        OfficeDrawingGroup group = Assert.Single(drawing.Elements.OfType<OfficeDrawingGroup>());
        OfficeDrawingTilingPattern pattern = Assert.Single(group.Drawing.Elements.OfType<OfficeDrawingTilingPattern>());
        OfficeDrawingText text = Assert.Single(pattern.Tile.Elements.OfType<OfficeDrawingText>());

        Assert.Equal(OfficeColor.FromRgb(0, 255, 0), text.Color);
    }

    [Fact]
    public void RenderPage_ClipsTilingPatternFillThatOverlapsPageEdge() {
        byte[] pdf = BuildSingleStreamPdf(
            "/Pattern cs\n/P1 scn\n-10 40 100 80 re f",
            "<< /Pattern << /P1 5 0 R >> >>",
            BuildStreamObject(
                5,
                "<< /Type /Pattern /PatternType 1 /PaintType 1 /TilingType 1 /BBox [0 0 10 10] /XStep 20 /YStep 20 /Resources << >>",
                "1 0 0 rg\n0 0 10 10 re f"));

        OfficeRasterImage raster = OfficeDrawingRasterRenderer.Render(PdfPageImageRenderer.RenderPage(pdf));

        Assert.Equal(OfficeColor.Red, raster.GetPixel(5, 155));
        Assert.Equal(OfficeColor.Transparent, raster.GetPixel(15, 155));
    }

    [Theory]
    [InlineData("/DeviceGray", "0.25 g")]
    [InlineData("[/DeviceGray]", "/Explicit cs 0.25 sc")]
    public void UncoloredPatternUsesTheSameGrayDefaultAsOrdinaryFill(string device, string referenceFill) {
        const string calibrated = "[/CalGray << /WhitePoint [0.9505 1 1.089] /Gamma 4 >>]";
        byte[] pdf = BuildSingleStreamPdf(
            "/PatternGray cs 0.25 /P1 scn 20 40 100 80 re f " + referenceFill + " 130 40 20 20 re f",
            "<< /ColorSpace << /PatternGray [/Pattern " + device + "] /DefaultGray " + calibrated + " /Explicit " + calibrated + " >> /Pattern << /P1 5 0 R >> >>",
            BuildStreamObject(5, "<< /Type /Pattern /PatternType 1 /PaintType 2 /TilingType 1 /BBox [0 0 10 10] /XStep 20 /YStep 20 /Resources << >>",
                "0 0 10 10 re f"));
        OfficeRasterImage raster = OfficeDrawingRasterRenderer.Render(PdfPageImageRenderer.RenderPage(pdf));
        OfficeColor gray = raster.GetPixel(135, 155);
        Assert.InRange(gray.R, 0, 25);
        Assert.Equal(gray, raster.GetPixel(25, 155));
    }

    [Fact]
    public void SurplusRestoreCannotReleaseSoftMaskFormClipForText() {
        static OfficeRasterImage Mask(string prefix) {
            byte[] pdf = BuildSingleStreamPdf(
                "/GS gs 0 0 200 200 re f",
                "<< /ExtGState << /GS << /SMask << /S /Alpha /G 5 0 R >> >> >> >>",
                BuildStreamObject(5, "<< /Type /XObject /Subtype /Form /BBox [0 0 60 150] /Group << /S /Transparency /I true /CS /DeviceGray >> " +
                    "/Resources << /Font << /F1 << /Type /Font /Subtype /Type1 /BaseFont /Helvetica >> >> >>",
                    prefix + "BT /F1 24 Tf 10 60 Td (A) Tj 90 0 Td (B) Tj ET"));
            var group = Assert.Single(PdfPageImageRenderer.RenderPage(pdf).Elements.OfType<OfficeDrawingEffectGroup>());
            return OfficeDrawingRasterRenderer.Render(group.SoftMask!.Drawing);
        }
        var expected = Mask("");
        Assert.Contains(expected.GetPixels(), value => value != 0);
        Assert.Equal(expected.GetPixels(), Mask("Q ").GetPixels());
    }

    [Fact]
    public void TextSpansInterleaveRepeatedFormInvocationsAtTheirDrawingPositions() {
        const string font = "/Font << /F1 << /Type /Font /Subtype /Type1 /BaseFont /Helvetica >> >>";
        byte[] pdf = BuildSingleStreamPdf(
            "BT /F1 12 Tf 10 100 Td (A) Tj ET /Fm Do BT /F1 12 Tf 60 100 Td (C) Tj ET /Fm Do",
            "<< " + font + " /XObject << /Fm 5 0 R >> >>",
            BuildStreamObject(5, "<< /Type /XObject /Subtype /Form /BBox [0 0 200 200] /Resources << " + font + " >>",
                "BT /F1 12 Tf 30 100 Td (B) Tj ET"));
        var spans = PdfReadDocument.Open(pdf).Pages[0].GetTextSpans();
        Assert.Equal(new[] { "A", "B", "C", "B" }, spans.Select(span => span.Text));
    }

    [Fact]
    public void RenderPage_UsesDeclaredCmykBaseColorForUncoloredTilingPattern() {
        byte[] pdf = BuildSingleStreamPdf(
            "/PatternCmyk cs\n0 1 1 0 /P1 scn\n20 40 100 80 re f",
            "<< /ColorSpace << /PatternCmyk [ /Pattern /DeviceCMYK ] >> /Pattern << /P1 5 0 R >> >>",
            BuildStreamObject(
                5,
                "<< /Type /Pattern /PatternType 1 /PaintType 2 /TilingType 1 /BBox [0 0 10 10] /XStep 20 /YStep 20 /Resources << >>",
                "0 g\n0 0 10 10 re f"));

        OfficeRasterImage raster = OfficeDrawingRasterRenderer.Render(PdfPageImageRenderer.RenderPage(pdf));

        Assert.Equal(OfficeColor.FromRgb(237, 28, 36), raster.GetPixel(25, 155));
    }

    [Fact]
    public void RenderPage_ClearsPreviousShadingWhenTilingPatternIsSelected() {
        byte[] pdf = BuildSingleStreamPdf(
            "/Pattern cs\n/S1 scn\n/P1 scn\n20 40 100 80 re f",
            "<< /Pattern << /S1 5 0 R /P1 6 0 R >> >>",
            "5 0 obj\n<< /Type /Pattern /PatternType 2 /Shading << /ShadingType 2 /ColorSpace /DeviceRGB /Coords [20 80 120 80] /Function << /FunctionType 2 /Domain [0 1] /C0 [0 0 1] /C1 [0 0 1] /N 1 >> /Extend [true true] >> >>\nendobj",
            BuildStreamObject(
                6,
                "<< /Type /Pattern /PatternType 1 /PaintType 1 /TilingType 1 /BBox [0 0 10 10] /XStep 20 /YStep 20 /Resources << >>",
                "1 0 0 rg\n0 0 10 10 re f"));

        OfficeRasterImage raster = OfficeDrawingRasterRenderer.Render(PdfPageImageRenderer.RenderPage(pdf));

        Assert.Equal(OfficeColor.Red, raster.GetPixel(25, 155));
        Assert.Equal(OfficeColor.Transparent, raster.GetPixel(35, 155));
    }

    [Fact]
    public void RenderPage_ProjectsStrokeTilingPatternThroughVectorMask() {
        byte[] pdf = BuildSingleStreamPdf(
            "/Pattern CS\n/P1 SCN\n8 w\n20 40 100 80 re S\n20 20 m\n120 20 l\nS",
            "<< /Pattern << /P1 5 0 R >> >>",
            BuildStreamObject(
                5,
                "<< /Type /Pattern /PatternType 1 /PaintType 1 /TilingType 1 /BBox [0 0 10 10] /XStep 20 /YStep 20 /Resources << >>",
                "1 0 0 rg\n0 0 10 10 re f"));

        OfficeRasterImage raster = OfficeDrawingRasterRenderer.Render(PdfPageImageRenderer.RenderPage(pdf));
        PdfPageRenderResult result = Assert.Single(PdfPageImageRenderer.RenderPages(pdf));

        Assert.Equal(OfficeColor.Red, raster.GetPixel(21, 155));
        Assert.Equal(OfficeColor.Transparent, raster.GetPixel(30, 155));
        Assert.Equal(OfficeColor.Red, raster.GetPixel(21, 178));
        Assert.Equal(OfficeColor.Transparent, raster.GetPixel(30, 178));
        Assert.Equal(OfficeColor.Transparent, raster.GetPixel(21, 170));
        Assert.DoesNotContain(result.CapabilityDiagnostics, diagnostic => diagnostic.Code == PdfRenderCapabilities.UnsupportedTilingPatternId);
    }

    [Fact]
    public void RenderPage_ReportsMalformedTilingPatternInsteadOfClaimingSupport() {
        byte[] pdf = BuildSingleStreamPdf(
            "/Pattern cs\n/P1 scn\n20 40 100 80 re f",
            "<< /Pattern << /P1 5 0 R >> >>",
            BuildStreamObject(
                5,
                "<< /Type /Pattern /PatternType 1 /PaintType 1 /TilingType 1 /BBox [0 0 10 10] /XStep 0 /YStep 20 /Resources << >>",
                "1 0 0 rg\n0 0 10 10 re f"));

        PdfPageRenderResult result = Assert.Single(PdfPageImageRenderer.RenderPages(pdf));

        Assert.Contains(result.CapabilityDiagnostics, diagnostic => diagnostic.Code == PdfRenderCapabilities.UnsupportedTilingPatternId);
    }

    [Fact]
    public void RenderPage_ReportsNonInvertibleTilingPatternMatrixInsteadOfThrowing() {
        byte[] pdf = BuildSingleStreamPdf(
            "/Pattern cs\n/P1 scn\n20 40 100 80 re f",
            "<< /Pattern << /P1 5 0 R >> >>",
            BuildStreamObject(
                5,
                "<< /Type /Pattern /PatternType 1 /PaintType 1 /TilingType 1 /BBox [0 0 10 10] /XStep 20 /YStep 20 /Matrix [0 0 0 0 0 0] /Resources << >>",
                "1 0 0 rg\n0 0 10 10 re f"));

        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);
        PdfPageRenderResult result = Assert.Single(PdfPageImageRenderer.RenderPages(pdf));

        Assert.DoesNotContain(drawing.Elements, element => element is OfficeDrawingTilingPattern);
        Assert.Contains(result.CapabilityDiagnostics, diagnostic => diagnostic.Code == PdfRenderCapabilities.UnsupportedTilingPatternId);
    }

    [Fact]
    public void RenderPage_ReportsSoftMaskWithoutTransparencyGroup() {
        byte[] pdf = BuildSingleStreamPdf(
            "/GS1 gs\n1 0 0 rg\n0 0 120 200 re f",
            "<< /ExtGState << /GS1 5 0 R >> >>",
            "5 0 obj\n<< /Type /ExtGState /SMask 6 0 R >>\nendobj",
            "6 0 obj\n<< /S /Alpha /G 7 0 R >>\nendobj",
            BuildStreamObject(7, "<< /Type /XObject /Subtype /Form /BBox [0 0 120 200] /Resources << >>", "1 g\n0 0 120 200 re f"));

        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);
        PdfPageRenderResult result = Assert.Single(PdfPageImageRenderer.RenderPages(pdf));

        Assert.DoesNotContain(drawing.Elements, element => element is OfficeDrawingEffectGroup);
        Assert.Contains(result.CapabilityDiagnostics, diagnostic => diagnostic.Code == PdfRenderCapabilities.UnsupportedSoftMaskId);
    }

    [Fact]
    public void RenderPage_InheritsOpacityIntoFormInlineImage() {
        byte[] pdf = BuildSingleStreamPdf(
            """
            /GS1 gs
            /Fm1 Do
            """,
            "<< /XObject << /Fm1 5 0 R >> /ExtGState << /GS1 6 0 R >> >>",
            BuildStreamObject(5, "<< /Type /XObject /Subtype /Form /Resources << >>", """
                q
                20 0 0 20 40 80 cm
                BI
                /W 1
                /H 1
                /CS /RGB
                /BPC 8
                ID
                abc
                EI
                Q
                """),
            "6 0 obj\n<< /Type /ExtGState /ca 0.4 >>\nendobj");

        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);

        var image = Assert.Single(drawing.Images);
        Assert.Equal(0.4D, image.Opacity, 3);
    }

    [Fact]
    public void RenderPage_AppliesTextExtGStateOpacity() {
        byte[] pdf = BuildSingleStreamPdf(
            """
            /GS1 gs
            BT
            /F1 20 Tf
            1 0 0 rg
            40 100 Td
            (Transparent) Tj
            ET
            """,
            "<< /Font << /F1 5 0 R >> /ExtGState << /GS1 6 0 R >> >>",
            "5 0 obj\n<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>\nendobj",
            "6 0 obj\n<< /Type /ExtGState /ca 0.25 >>\nendobj");

        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);
        string svg = Encoding.UTF8.GetString(PdfPageImageRenderer.RenderPageAsSvg(pdf));

        OfficeDrawingText text = Assert.Single(drawing.Elements.OfType<OfficeDrawingText>());
        Assert.Equal("Transparent", text.Text);
        Assert.Equal(OfficeColor.FromRgba(255, 0, 0, 64), text.Color);
        Assert.Contains("fill-opacity", svg, StringComparison.Ordinal);
        Assert.Contains("Transparent", svg, StringComparison.Ordinal);
    }

    [Fact]
    public void RenderPage_PreservesPdfPainterOrderAcrossTextAndImages() {
        byte[] pdf = BuildSingleStreamPdfWithBinaryImageXObject(
            CompressWithDeflate(new byte[] { 0, 255, 0 }),
            colorSpace: "/DeviceRGB",
            imageWidth: 1,
            extraResourceEntries: " /Font << /F1 6 0 R >>",
            contentStream: """
                BT /F1 12 Tf 20 150 Td (Before) Tj ET
                q
                20 0 0 20 40 80 cm
                /Im1 Do
                Q
                BT /F1 12 Tf 20 120 Td (After) Tj ET
                """,
            extraObjects: new[] { "6 0 obj\n<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>\nendobj" });

        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);

        OfficeDrawingElement[] painted = drawing.Elements
            .Where(element => element is OfficeDrawingText || element is OfficeDrawingImage)
            .ToArray();
        Assert.Collection(
            painted,
            element => Assert.Equal("Before", Assert.IsType<OfficeDrawingText>(element).Text),
            element => Assert.IsType<OfficeDrawingImage>(element),
            element => Assert.Equal("After", Assert.IsType<OfficeDrawingText>(element).Text));
    }

    [Fact]
    public void RenderPage_RendersHairlineStrokeAsDrawableWidth() {
        byte[] pdf = BuildSingleStreamPdf("""
            0 w
            1 0 0 RG
            20 20 m
            120 20 l
            S
            """);

        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);

        OfficeDrawingShape line = Assert.Single(drawing.Shapes, shape => shape.Shape.Kind == OfficeShapeKind.Line);
        Assert.True(line.Shape.StrokeWidth > 0D);
    }

    [Fact]
    public void CanvasDrawingPreservesDeviceHairlinesAlongsideFixedWidthStrokes() {
        var input = BuildSingleStreamPdf("""
            0 0 0 RG
            0 w
            20 20 m 120 20 l S
            20 40 100 30 re S
            2 w
            20 80 100 30 re S
            """);
        var drawing = PdfPageImageRenderer.RenderPage(input);
        Assert.Collection(drawing.Shapes,
            line => Assert.True(line.Shape.StrokeHairline),
            frame => Assert.True(frame.Shape.StrokeHairline),
            thick => Assert.False(thick.Shape.StrokeHairline));
        var zero = OfficeLength.Points(0);
        using var pdf = PdfDocument.Create(builder => builder.Page(page => page.Margin(zero).Canvas(canvas =>
            canvas.Drawing(drawing, zero, zero, OfficeLength.Points(drawing.Width), OfficeLength.Points(drawing.Height)))));
        var primitives = PdfReadDocument.Open(pdf.ToBytes()).Pages[0].GetIdentityVisualPrimitives();
        Assert.Equal(2, primitives.Count(item => item.IsHairlineStroke));
        var fixedWidth = Assert.Single(primitives, item => !item.IsHairlineStroke && item.StrokeColor != null);
        Assert.Equal(2D, fixedWidth.StrokeWidth, 3);
    }

    [Fact]
    public void RenderPage_ProjectsPdfBaseFontIntoDrawingTextFont() {
        byte[] pdf = BuildSingleStreamPdf(
            """
            BT
            /F1 18 Tf
            40 100 Td
            (Courier face) Tj
            ET
            """,
            "<< /Font << /F1 5 0 R >> >>",
            "5 0 obj\n<< /Type /Font /Subtype /Type1 /BaseFont /Courier-BoldOblique >>\nendobj");

        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);

        OfficeDrawingText text = Assert.Single(drawing.Elements.OfType<OfficeDrawingText>());
        Assert.Equal("Courier face", text.Text);
        Assert.Equal("Courier New", text.Font.FamilyName);
        Assert.True(text.Font.IsBold);
        Assert.True(text.Font.IsItalic);
    }

    [Fact]
    public void TextParser_PreservesDistinctEmbeddedSubsetFontIdentities() {
        var first = new PdfFontResource("F1", "ABCDEF+Arial", "WinAnsiEncoding", hasToUnicode: false, embeddedTrueTypeFont: new byte[] { 1, 2, 3 });
        var second = new PdfFontResource("F2", "GHIJKL+Arial", "WinAnsiEncoding", hasToUnicode: false, embeddedTrueTypeFont: new byte[] { 4, 5, 6 });
        var fonts = new Dictionary<string, PdfFontResource>(StringComparer.Ordinal) {
            ["F1"] = first,
            ["F2"] = second
        };

        List<PdfTextSpan> spans = TextContentParser.Parse(
            "BT /F1 12 Tf (First) Tj /F2 12 Tf (Second) Tj ET",
            (_, bytes) => Encoding.ASCII.GetString(bytes),
            (_, bytes) => bytes.Length * 500D,
            baseFontForResource: resource => fonts[resource].BaseFont,
            drawingFontFamilyForResource: resource => fonts[resource].DrawingFontFamily);

        Assert.Collection(
            spans,
            span => {
                Assert.Equal("ABCDEF+Arial", span.BaseFont);
                Assert.Equal(first.DrawingFontFamily, span.DrawingFontFamily);
            },
            span => {
                Assert.Equal("GHIJKL+Arial", span.BaseFont);
                Assert.Equal(second.DrawingFontFamily, span.DrawingFontFamily);
            });
        Assert.NotEqual(spans[0].DrawingFontFamily, spans[1].DrawingFontFamily);
    }

    [Fact]
    public void RenderPage_AppliesDeviceGrayImageXObjectDecodeArray() {
        byte[] pdf = BuildSingleStreamPdfWithBinaryImageXObject(
            CompressWithDeflate(new byte[] { 0, 255 }),
            colorSpace: "/DeviceGray",
            imageWidth: 2,
            extraImageEntries: " /Decode [1 0]");

        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);

        var image = Assert.Single(drawing.Images);
        Assert.Equal("image/png", image.ContentType);
        Assert.Equal(0, PdfPngTestImages.ReadPngColorType(image.Bytes));
        Assert.Equal(new byte[] { 0, 255, 0 }, PdfPngTestImages.DecodeStoredPngIdat(image.Bytes));
    }

    [Fact]
    public void RenderPage_AppliesDeviceRgbImageXObjectDecodeArray() {
        byte[] pdf = BuildSingleStreamPdfWithBinaryImageXObject(
            CompressWithDeflate(new byte[] { 0, 128, 255 }),
            colorSpace: "/DeviceRGB",
            imageWidth: 1,
            extraImageEntries: " /Decode [1 0 0 1 0 1]");

        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);

        var image = Assert.Single(drawing.Images);
        Assert.Equal("image/png", image.ContentType);
        Assert.Equal(2, PdfPngTestImages.ReadPngColorType(image.Bytes));
        Assert.Equal(new byte[] { 0, 255, 128, 255 }, PdfPngTestImages.DecodeStoredPngIdat(image.Bytes));
    }

    [Fact]
    public void RenderPage_ProjectsAscii85FlateImageXObjectAsPng() {
        byte[] compressed = CompressWithDeflate(new byte[] { 255, 0, 0, 0, 255, 0 });
        byte[] encoded = Encoding.ASCII.GetBytes(EncodeAscii85(compressed));
        byte[] pdf = BuildSingleStreamPdfWithBinaryImageXObject(
            encoded,
            colorSpace: "/DeviceRGB",
            imageWidth: 2,
            imageFilterEntry: "/Filter [/ASCII85Decode /FlateDecode]");

        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);

        var image = Assert.Single(drawing.Images);
        Assert.Equal("image/png", image.ContentType);
        Assert.Equal(2, PdfPngTestImages.ReadPngColorType(image.Bytes));
        Assert.Equal(new byte[] { 0, 255, 0, 0, 0, 255, 0 }, PdfPngTestImages.DecodeStoredPngIdat(image.Bytes));
    }

    [Fact]
    public void RenderPage_ResolvesNamedDeviceRgbImageXObjectColorSpace() {
        byte[] pdf = BuildSingleStreamPdfWithBinaryImageXObject(
            CompressWithDeflate(new byte[] { 0, 128, 255 }),
            colorSpace: "/CsRgb",
            imageWidth: 1,
            extraResourceEntries: " /ColorSpace << /CsRgb /DeviceRGB >>");

        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);

        var image = Assert.Single(drawing.Images);
        Assert.Equal("image/png", image.ContentType);
        Assert.Equal(2, PdfPngTestImages.ReadPngColorType(image.Bytes));
        Assert.Equal(new byte[] { 0, 0, 128, 255 }, PdfPngTestImages.DecodeStoredPngIdat(image.Bytes));
    }

    [Fact]
    public void RenderPage_DecodesMismatchedPngPredictorBeforeWrappingImageXObject() {
        byte[] pdf = BuildSingleStreamPdfWithBinaryImageXObject(
            CompressWithDeflate(new byte[] { 1, 10, 10, 10, 10, 10, 10 }),
            colorSpace: "/DeviceRGB",
            imageWidth: 2,
            extraImageEntries: " /DecodeParms << /Predictor 12 /Colors 1 /BitsPerComponent 8 /Columns 6 >>");

        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);

        var image = Assert.Single(drawing.Images);
        Assert.Equal("image/png", image.ContentType);
        Assert.Equal(2, PdfPngTestImages.ReadPngColorType(image.Bytes));
        Assert.Equal(new byte[] { 0, 10, 20, 30, 40, 50, 60 }, PdfPngTestImages.DecodeStoredPngIdat(image.Bytes));
    }

    [Fact]
    public void RenderPage_DoesNotTreatMalformedPredictorBytesAsImagePixels() {
        byte[] malformedPredictedPixels = Enumerable.Range(0, 64).Select(value => (byte)value).ToArray();
        byte[] pdf = BuildSingleStreamPdfWithBinaryImageXObject(
            CompressWithDeflate(malformedPredictedPixels),
            colorSpace: "/DeviceRGB",
            imageWidth: 2,
            extraImageEntries: " /DecodeParms << /Predictor 12 /Colors 1 /BitsPerComponent 8 /Columns 6 >>");

        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);

        Assert.Empty(drawing.Images);
    }

    [Fact]
    public void RenderPage_AppliesDeviceRgbImageXObjectColorKeyMaskAsPngAlpha() {
        byte[] pdf = BuildSingleStreamPdfWithBinaryImageXObject(
            CompressWithDeflate(new byte[] { 255, 0, 0, 0, 255, 0 }),
            colorSpace: "/DeviceRGB",
            imageWidth: 2,
            extraImageEntries: " /Mask [0 10 250 255 0 10]");

        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);

        var image = Assert.Single(drawing.Images);
        Assert.Equal("image/png", image.ContentType);
        Assert.Equal(6, PdfPngTestImages.ReadPngColorType(image.Bytes));
        Assert.Equal(new byte[] { 0, 255, 0, 0, 255, 0, 255, 0, 0 }, PdfPngTestImages.DecodeStoredPngIdat(image.Bytes));
    }

    [Fact]
    public void RenderPage_AppliesDeviceCmykImageXObjectDecodeArray() {
        byte[] pdf = BuildSingleStreamPdfWithBinaryImageXObject(
            CompressWithDeflate(new byte[] { 0, 0, 0, 0 }),
            imageWidth: 1,
            extraImageEntries: " /Decode [1 0 0 1 0 1 0 1]");

        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);

        var image = Assert.Single(drawing.Images);
        Assert.Equal("image/png", image.ContentType);
        Assert.Equal(2, PdfPngTestImages.ReadPngColorType(image.Bytes));
        Assert.Equal(new byte[] { 0, 0, 173, 239 }, PdfPngTestImages.DecodeStoredPngIdat(image.Bytes));
    }

    [Fact]
    public void RenderPage_AppliesDeviceCmykImageXObjectColorKeyMaskAsPngAlpha() {
        byte[] cmykPixels = {
            255, 0, 0, 0,
            0, 255, 0, 0
        };
        byte[] pdf = BuildSingleStreamPdfWithBinaryImageXObject(
            CompressWithDeflate(cmykPixels),
            imageWidth: 2,
            extraImageEntries: " /Mask [255 255 0 0 0 0 0 0]");

        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);

        var image = Assert.Single(drawing.Images);
        Assert.Equal("image/png", image.ContentType);
        Assert.Equal(6, PdfPngTestImages.ReadPngColorType(image.Bytes));
        Assert.Equal(new byte[] { 0, 0, 173, 239, 0, 236, 0, 140, 255 }, PdfPngTestImages.DecodeStoredPngIdat(image.Bytes));
    }

    [Fact]
    public void RenderPage_ProjectsInlineDeviceRgbImageAsPng() {
        byte[] pdf = BuildInlineDeviceRgbImagePdf();

        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);

        var image = Assert.Single(drawing.Images);
        Assert.Equal("image/png", image.ContentType);
        Assert.Equal(2, PdfPngTestImages.ReadPngColorType(image.Bytes));
        Assert.Equal(new byte[] { 0, 0, 255, 0 }, PdfPngTestImages.DecodeStoredPngIdat(image.Bytes));
        Assert.Equal(40D, image.Projection.X, 1);
        Assert.Equal(100D, image.Projection.Y, 1);
        Assert.Equal(20D, image.Projection.Width, 1);
        Assert.Equal(20D, image.Projection.Height, 1);
    }

    [Fact]
    public void RenderPage_ResolvesNamedColorSpaceForFilteredInlineImage() {
        byte[] pdf = BuildInlineNamedDeviceRgbImagePdf();

        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);

        var image = Assert.Single(drawing.Images);
        Assert.Equal("image/png", image.ContentType);
        Assert.Equal(2, PdfPngTestImages.ReadPngColorType(image.Bytes));
        Assert.Equal(new byte[] { 0, 0, 255, 0 }, PdfPngTestImages.DecodeStoredPngIdat(image.Bytes));
        Assert.Equal(40D, image.Projection.X, 1);
        Assert.Equal(100D, image.Projection.Y, 1);
        Assert.Equal(20D, image.Projection.Width, 1);
        Assert.Equal(20D, image.Projection.Height, 1);
    }

    [Fact]
    public void RenderPage_ColorManagesAbbreviatedInlineDctImage() {
        byte[] pdf = BuildInlineDctImagePdf();

        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);

        var image = Assert.Single(drawing.Images);
        Assert.Equal("image/png", image.ContentType);
        Assert.True(OfficePngReader.TryDecode(image.Bytes, out OfficeRasterImage? raster));
        OfficeColor pixel = raster!.GetPixel(0, 0);
        Assert.InRange(pixel.R, 0, 35);
        Assert.InRange(pixel.G, 220, 255);
        Assert.InRange(pixel.B, 220, 255);
    }

    [Fact]
    public void RenderPage_ResolvesNamedColorSpaceBeforeScanningRawInlineImage() {
        byte[] pdf = BuildInlineNamedDeviceRgbRawImagePdf();

        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);

        var image = Assert.Single(drawing.Images);
        Assert.Equal("image/png", image.ContentType);
        Assert.Equal(16, PdfPngTestImages.DecodeStoredPngIdat(image.Bytes).Length);
        Assert.Contains(drawing.Shapes, item => item.Shape.FillColor == OfficeColor.FromRgb(0, 0, 255));
    }

    [Fact]
    public void RenderPage_FramesRawInlineIccBasedImageWithDirectColorSpaceArray() {
        byte[] pdf = BuildInlineDirectIccBasedRawImagePdf();

        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);

        var image = Assert.Single(drawing.Images);
        Assert.Equal("image/png", image.ContentType);
        Assert.Equal(7, PdfPngTestImages.DecodeStoredPngIdat(image.Bytes).Length);
        Assert.Contains(drawing.Shapes, item => item.Shape.FillColor == OfficeColor.FromRgb(0, 0, 255));
    }

    [Fact]
    public void RenderPage_PreservesRotatedImageXObjectProjection() {
        byte[] pdf = BuildSingleStreamPdfWithBinaryImageXObject(
            CompressWithDeflate(new byte[] { 255, 0, 0, 0, 0, 255 }),
            colorSpace: "/DeviceRGB",
            imageWidth: 2,
            contentStream: """
                q
                0 20 -20 0 100 80 cm
                /Im1 Do
                Q
                """);

        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);
        byte[] png = PdfPageImageRenderer.RenderPageAsPng(pdf);

        OfficeDrawingImage image = Assert.Single(drawing.Images);
        Assert.Equal(80D, image.Projection.X, 1);
        Assert.Equal(100D, image.Projection.Y, 1);
        Assert.Equal(20D, image.Projection.Width, 1);
        Assert.Equal(20D, image.Projection.Height, 1);
        Assert.Equal(-90D, image.Projection.RotationDegrees, 1);
        Assert.Equal(90D, image.Projection.RotationCenterX, 1);
        Assert.Equal(110D, image.Projection.RotationCenterY, 1);
        AssertPngSignature(png);
    }

    [Fact]
    public void RenderPage_AppliesRectangleClipToRotatedImageXObject() {
        byte[] pdf = BuildSingleStreamPdfWithBinaryImageXObject(
            CompressWithDeflate(new byte[] { 255, 0, 0, 0, 0, 255 }),
            colorSpace: "/DeviceRGB",
            imageWidth: 2,
            contentStream: """
                40 40 40 40 re
                W
                n
                q
                0 80 -80 0 120 40 cm
                /Im1 Do
                Q
                """);

        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);
        byte[] svg = PdfPageImageRenderer.RenderPageAsSvg(pdf);

        OfficeDrawingGroup group = Assert.Single(drawing.Elements.OfType<OfficeDrawingGroup>());
        Assert.Equal(OfficeClipPathKind.Rectangle, group.ClipPath.Kind);
        Assert.Equal(40D, group.ClipPath.Width, 1);
        Assert.Equal(40D, group.ClipPath.Height, 1);
        Assert.Contains("<clipPath", Encoding.UTF8.GetString(svg), StringComparison.Ordinal);
    }

    [Fact]
    public void RenderPage_PreservesMirroredImageXObjectProjection() {
        byte[] pdf = BuildSingleStreamPdfWithBinaryImageXObject(
            CompressWithDeflate(new byte[] { 255, 0, 0, 0, 0, 255 }),
            colorSpace: "/DeviceRGB",
            imageWidth: 2,
            contentStream: """
                q
                -20 0 0 20 100 80 cm
                /Im1 Do
                Q
                """);

        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);
        byte[] png = PdfPageImageRenderer.RenderPageAsPng(pdf);

        OfficeDrawingImage image = Assert.Single(drawing.Images);
        Assert.Equal(80D, image.Projection.X, 1);
        Assert.Equal(100D, image.Projection.Y, 1);
        Assert.Equal(20D, image.Projection.Width, 1);
        Assert.Equal(20D, image.Projection.Height, 1);
        Assert.True(image.Projection.FlipHorizontal);
        Assert.False(image.Projection.FlipVertical);
        Assert.Equal(0D, image.Projection.RotationDegrees, 1);
        AssertPngSignature(png);
    }

    [Fact]
    public void RenderPage_ProjectsImageMaskXObjectAsPngAlpha() {
        byte[] pdf = BuildSingleStreamPdfWithBinaryImageXObject(
            CompressWithDeflate(new byte[] { 0xA0 }),
            colorSpace: string.Empty,
            bitsPerComponent: 1,
            imageWidth: 4,
            extraImageEntries: " /ImageMask true");

        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);

        var image = Assert.Single(drawing.Images);
        Assert.Equal("image/png", image.ContentType);
        AssertStencil(image.Bytes, OfficeColor.Black, false, true, false, true);
    }

    [Fact]
    public void RenderPage_AppliesImageMaskXObjectDecodeArray() {
        byte[] pdf = BuildSingleStreamPdfWithBinaryImageXObject(
            CompressWithDeflate(new byte[] { 0x80 }),
            colorSpace: string.Empty,
            bitsPerComponent: 1,
            imageWidth: 2,
            extraImageEntries: " /ImageMask true /Decode [1 0]");

        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);

        var image = Assert.Single(drawing.Images);
        Assert.Equal("image/png", image.ContentType);
        AssertStencil(image.Bytes, OfficeColor.Black, true, false);
    }

    /// <summary>A stencil paints where its samples decode to 0 (ISO 32000-1, 8.9.6.2).</summary>
    private static void AssertStencil(byte[] png, OfficeColor paint, params bool[] painted) {
        Assert.True(OfficeRasterImageDecoder.TryDecode(png, out OfficeRasterImage? stencil));
        Assert.Equal((painted.Length, 1), (stencil!.Width, stencil.Height));
        for (int x = 0; x < painted.Length; x++) {
            OfficeColor pixel = stencil.GetPixel(x, 0);
            Assert.Equal(painted[x] ? (byte)255 : (byte)0, pixel.A);
            if (painted[x]) Assert.Equal(paint, pixel);
        }
    }

    [Fact]
    public void RenderPage_ProjectsImageMaskXObjectWithCurrentFillColor() {
        byte[] pdf = BuildSingleStreamPdfWithBinaryImageXObject(
            CompressWithDeflate(new byte[] { 0x80 }),
            colorSpace: string.Empty,
            bitsPerComponent: 1,
            imageWidth: 2,
            extraImageEntries: " /ImageMask true",
            contentStream: """
                1 0 0 rg
                q
                20 0 0 20 40 80 cm
                /Im1 Do
                Q
                0 0 1 rg
                q
                20 0 0 20 80 80 cm
                /Im1 Do
                Q
                """);

        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);

        Assert.Equal(2, drawing.Images.Count);
        AssertStencil(drawing.Images[0].Bytes, OfficeColor.Red, false, true);
        AssertStencil(drawing.Images[1].Bytes, OfficeColor.Blue, false, true);
    }

    [Fact]
    public void RenderPage_ProjectsIndexedImageXObjectPaletteAsPng() {
        byte[] pdf = BuildSingleStreamPdfWithBinaryImageXObject(
            CompressWithDeflate(new byte[] { 0x19 }),
            colorSpace: "[/Indexed /DeviceRGB 2 <FF000000FF000000FF>]",
            bitsPerComponent: 2,
            imageWidth: 4);

        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);

        var image = Assert.Single(drawing.Images);
        Assert.Equal("image/png", image.ContentType);
        Assert.Equal(3, PdfPngTestImages.ReadPngColorType(image.Bytes));
        Assert.Equal(new byte[] { 255, 0, 0, 0, 255, 0, 0, 0, 255, 0, 255, 0 }, PdfPngTestImages.DecodeRgb(image.Bytes));
    }

    [Fact]
    public void RenderPage_ResolvesNamedIndexedImageXObjectColorSpace() {
        byte[] pdf = BuildSingleStreamPdfWithBinaryImageXObject(
            CompressWithDeflate(new byte[] { 0x19 }),
            colorSpace: "/CsIndexed",
            bitsPerComponent: 2,
            imageWidth: 4,
            extraResourceEntries: " /ColorSpace << /CsIndexed [/Indexed /DeviceRGB 2 <FF000000FF000000FF>] >>");

        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);
        PdfPageRenderResult result = Assert.Single(PdfPageImageRenderer.RenderPages(
            pdf,
            options: new PdfImageExportOptions { Format = global::OfficeIMO.OfficeImageExportFormat.Svg }));

        var image = Assert.Single(drawing.Images);
        Assert.Equal("image/png", image.ContentType);
        Assert.Equal(3, PdfPngTestImages.ReadPngColorType(image.Bytes));
        Assert.Equal(new byte[] { 255, 0, 0, 0, 255, 0, 0, 0, 255, 0, 255, 0 }, PdfPngTestImages.DecodeRgb(image.Bytes));
        Assert.DoesNotContain(result.CapabilityDiagnostics, diagnostic => diagnostic.Code == "render.resource.colorspace-unsupported");
    }

    [Fact]
    public void RenderPage_ProjectsNamedSeparationImageXObjectColorSpace() {
        byte[] pdf = BuildSingleStreamPdfWithBinaryImageXObject(
            CompressWithDeflate(new byte[] { 0x7F }),
            colorSpace: "/CsSpot",
            imageWidth: 1,
            extraResourceEntries: " /ColorSpace << /CsSpot [/Separation /Spot /DeviceRGB 7 0 R] >>",
            extraObjects: new[] {
                "7 0 obj\n<< /FunctionType 2 /Domain [0 1] /C0 [0 0 0] /C1 [1 0 0] /N 1 >>\nendobj"
            });

        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);
        PdfPageRenderResult result = Assert.Single(PdfPageImageRenderer.RenderPages(
            pdf,
            options: new PdfImageExportOptions { Format = global::OfficeIMO.OfficeImageExportFormat.Svg, ContinueOnError = true }));

        Assert.Equal("image/png", Assert.Single(drawing.Images).ContentType);
        Assert.DoesNotContain(
            result.CapabilityDiagnostics,
            diagnostic => diagnostic.Code == PdfRenderCapabilities.ColorSpaceId &&
                diagnostic.Subject == "CsSpot");
    }

    [Fact]
    public void RenderPage_DoesNotReportUnusedImageXObjectColorSpace() {
        byte[] pdf = BuildSingleStreamPdfWithBinaryImageXObject(
            CompressWithDeflate(new byte[] { 0x7F }),
            colorSpace: "/CsSpot",
            imageWidth: 1,
            contentStream: "q\nQ",
            extraResourceEntries: " /ColorSpace << /CsSpot [/Separation /Spot /DeviceRGB 7 0 R] >>",
            extraObjects: new[] {
                "7 0 obj\n<< /FunctionType 2 /Domain [0 1] /C0 [0 0 0] /C1 [1 0 0] /N 1 >>\nendobj"
            });

        PdfPageRenderResult result = Assert.Single(PdfPageImageRenderer.RenderPages(
            pdf,
            options: new PdfImageExportOptions { Format = global::OfficeIMO.OfficeImageExportFormat.Svg, ContinueOnError = true }));

        Assert.DoesNotContain(
            result.CapabilityDiagnostics,
            diagnostic => diagnostic.Code == PdfRenderCapabilities.ColorSpaceId &&
                diagnostic.Subject == "CsSpot");
    }

    [Fact]
    public void RenderPage_RejectsIndexedPaletteStreamWithUnsupportedFilter() {
        byte[] pdf = BuildSingleStreamPdfWithBinaryImageXObject(
            CompressWithDeflate(new byte[] { 0x00 }),
            colorSpace: "/CsIndexed",
            imageWidth: 1,
            extraResourceEntries: " /ColorSpace << /CsIndexed [/Indexed /DeviceRGB 1 7 0 R] >>",
            extraObjects: new[] {
                "7 0 obj\n<< /Filter /UnsupportedPaletteFilter /Length 6 >>\nstream\nABCDEF\nendstream\nendobj"
            });

        PdfPageRenderResult result = Assert.Single(PdfPageImageRenderer.RenderPages(
            pdf,
            options: new PdfImageExportOptions { Format = global::OfficeIMO.OfficeImageExportFormat.Svg, ContinueOnError = true }));

        Assert.Contains(
            result.CapabilityDiagnostics,
            diagnostic => diagnostic.Code == PdfRenderCapabilities.ColorSpaceId &&
                diagnostic.Subject == "CsIndexed");
    }

    [Fact]
    public void RenderPage_ProjectsNamedSeparationInlineImageColorSpace() {
        byte[] pdf = BuildSingleStreamPdf(
            "BI\n/W 1\n/H 1\n/CS /CsSpot\n/BPC 8\nID\nA\nEI",
            "<< /ColorSpace << /CsSpot [/Separation /Spot /DeviceRGB 5 0 R] >> >>",
            "5 0 obj\n<< /FunctionType 2 /Domain [0 1] /C0 [0 0 0] /C1 [1 0 0] /N 1 >>\nendobj");

        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);
        PdfPageRenderResult result = Assert.Single(PdfPageImageRenderer.RenderPages(
            pdf,
            options: new PdfImageExportOptions { Format = global::OfficeIMO.OfficeImageExportFormat.Svg, ContinueOnError = true }));

        Assert.Equal("image/png", Assert.Single(drawing.Images).ContentType);
        Assert.DoesNotContain(
            result.CapabilityDiagnostics,
            diagnostic => diagnostic.Code == PdfRenderCapabilities.ColorSpaceId &&
                diagnostic.Subject == "CsSpot");
    }

    [Fact]
    public void RenderPage_ProjectsSeparationContentColorSpaceThroughAlternate() {
        byte[] pdf = BuildSingleStreamPdf(
            """
            /CsSpot cs
            0.5 scn
            40 80 70 40 re
            f
            """,
            "<< /ColorSpace << /CsUnused [/DeviceN [/Cyan] /DeviceCMYK 5 0 R] /CsSpot [/Separation /Spot /DeviceRGB 5 0 R] >> >>",
            "5 0 obj\n<< /FunctionType 2 /Domain [0 1] /C0 [0 0 0] /C1 [1 0 0] /N 1 >>\nendobj");

        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);
        PdfPageRenderResult result = Assert.Single(PdfPageImageRenderer.RenderPages(
            pdf,
            options: new PdfImageExportOptions { Format = global::OfficeIMO.OfficeImageExportFormat.Svg }));

        Assert.Contains(drawing.Shapes, item => item.Shape.FillColor == OfficeColor.FromRgb(128, 0, 0));
        Assert.DoesNotContain(result.CapabilityDiagnostics, item => item.Code == PdfRenderCapabilities.ColorSpaceId);
    }

    [Fact]
    public void RenderPage_RejectsTintTransformWithoutRequiredDomainAndFailsNoLossPolicy() {
        byte[] pdf = BuildSingleStreamPdf(
            "/CsSpot cs\n0.5 scn\n40 80 70 40 re\nf",
            "<< /ColorSpace << /CsSpot [/Separation /Spot /DeviceRGB 5 0 R] >> >>",
            "5 0 obj\n<< /FunctionType 2 /C0 [0 0 0] /C1 [1 0 0] /N 1 >>\nendobj");

        PdfReadPage page = PdfReadDocument.Open(pdf).Pages[0];
        OfficeImageExportResult result = page.ToImage();

        Assert.Contains(result.Diagnostics, diagnostic => diagnostic.Code == PdfRenderCapabilities.ColorSpaceId);
        Assert.Throws<OfficeConversionException>(() => page.ToImage(
            new PdfImageExportOptions { LossPolicy = OfficeLossPolicy.Fail }));
    }

    [Fact]
    public void RenderPage_ProjectsIndexedAndDeviceNContentColorSpaces() {
        byte[] pdf = BuildSingleStreamPdf(
            """
            /CsIndexed cs
            1 scn
            20 80 40 40 re
            f
            /CsDeviceN cs
            0 1 1 0 scn
            80 80 40 40 re
            f
            """,
            "<< /ColorSpace << /CsIndexed [/Indexed /DeviceRGB 1 <FF000000FF00>] /CsDeviceN [/DeviceN [/Cyan /Magenta /Yellow /Black] /DeviceCMYK 5 0 R] >> >>",
            "5 0 obj\n<< /FunctionType 4 /Domain [0 1 0 1 0 1 0 1] /Range [0 1 0 1 0 1 0 1] /Length 2 >>\nstream\n{}\nendstream\nendobj");

        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);
        PdfPageRenderResult result = Assert.Single(PdfPageImageRenderer.RenderPages(
            pdf,
            options: new PdfImageExportOptions { Format = global::OfficeIMO.OfficeImageExportFormat.Svg }));

        Assert.Contains(drawing.Shapes, item => item.Shape.FillColor == OfficeColor.FromRgb(0, 255, 0));
        Assert.Contains(drawing.Shapes, item => item.Shape.FillColor == OfficeColor.FromRgb(237, 28, 36));
        Assert.DoesNotContain(result.CapabilityDiagnostics, item => item.Code == PdfRenderCapabilities.ColorSpaceId);
    }

    [Fact]
    public void RenderPage_AppliesIndexedImageXObjectDecodeArray() {
        byte[] pdf = BuildSingleStreamPdfWithBinaryImageXObject(
            CompressWithDeflate(new byte[] { 0x1C }),
            colorSpace: "[/Indexed /DeviceRGB 2 <FF000000FF000000FF>]",
            bitsPerComponent: 2,
            imageWidth: 3,
            extraImageEntries: " /Decode [2 0]");

        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);

        var image = Assert.Single(drawing.Images);
        Assert.Equal("image/png", image.ContentType);
        Assert.Equal(new byte[] { 0, 0, 255, 0, 255, 0, 255, 0, 0 }, PdfPngTestImages.DecodeRgb(image.Bytes));
    }

    [Fact]
    public void RenderPage_ProjectsFilledAndStrokedRectanglesFromGeneratedPdf() {
        byte[] pdf = PdfDocument.Create()
            .Rectangle(120, 40, strokeColor: global::OfficeIMO.OfficeColor.FromRgb(0, 64, 128), strokeWidth: 2, fillColor: global::OfficeIMO.OfficeColor.FromRgb(204, 238, 255))
            .ToBytes();

        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);

        OfficeDrawingShape shape = Assert.Single(drawing.Shapes, item =>
            item.Shape.Kind == OfficeShapeKind.Rectangle &&
            item.Shape.FillColor == OfficeColor.FromRgb(204, 238, 255));
        Assert.Equal(OfficeColor.FromRgb(204, 238, 255), shape.Shape.FillColor);
        Assert.Equal(OfficeColor.FromRgb(0, 64, 128), shape.Shape.StrokeColor);
        Assert.Equal(2D, shape.Shape.StrokeWidth);
    }

    [Fact]
    public void RenderPage_ProjectsLegacyUppercaseFillOperator() {
        byte[] pdf = BuildSingleStreamPdf("""
            0 0.5 0 rg
            40 80 100 40 re
            F
            """);

        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);
        byte[] svg = PdfPageImageRenderer.RenderPageAsSvg(pdf);
        byte[] png = PdfPageImageRenderer.RenderPageAsPng(pdf);

        OfficeDrawingShape shape = Assert.Single(drawing.Shapes, item =>
            item.Shape.Kind == OfficeShapeKind.Rectangle &&
            item.Shape.FillColor == OfficeColor.FromRgb(0, 128, 0));
        Assert.Equal(40D, shape.X, 1);
        Assert.Equal(80D, shape.Y, 1);
        Assert.Equal(100D, shape.Shape.Width, 1);
        Assert.Equal(40D, shape.Shape.Height, 1);

        string svgText = Encoding.UTF8.GetString(svg);
        Assert.Contains("<rect", svgText, StringComparison.Ordinal);
        Assert.Contains("#008000", svgText, StringComparison.OrdinalIgnoreCase);
        AssertPngSignature(png);
    }

    [Fact]
    public void RenderPage_ProjectsCmykFillAndStrokeOperators() {
        byte[] pdf = BuildSingleStreamPdf("""
            1 0 0 0 k
            0 1 0 0 K
            3 w
            40 80 120 40 re
            B
            """);

        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);

        OfficeDrawingShape shape = Assert.Single(drawing.Shapes, item =>
            item.Shape.Kind == OfficeShapeKind.Rectangle &&
            item.Shape.FillColor == OfficeColor.FromRgb(0, 173, 239));
        Assert.Equal(OfficeColor.FromRgb(0, 173, 239), shape.Shape.FillColor);
        Assert.Equal(OfficeColor.FromRgb(236, 0, 140), shape.Shape.StrokeColor);
        Assert.Equal(3D, shape.Shape.StrokeWidth);
    }

    [Fact]
    public void RenderPage_ProjectsColorSpaceSetColorOperators() {
        byte[] pdf = BuildSingleStreamPdf("""
            /DeviceRGB cs
            0.2 0.4 0.6 sc
            /DeviceGray CS
            0.25 SC
            4 w
            40 80 80 40 re
            B
            /DeviceCMYK cs
            0 1 1 0 scn
            140 80 40 40 re
            f
            """);

        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);

        OfficeDrawingShape rgbShape = Assert.Single(drawing.Shapes, item =>
            item.Shape.Kind == OfficeShapeKind.Rectangle &&
            item.Shape.FillColor == OfficeColor.FromRgb(51, 102, 153));
        Assert.Equal(OfficeColor.FromRgb(64, 64, 64), rgbShape.Shape.StrokeColor);
        Assert.Equal(4D, rgbShape.Shape.StrokeWidth);

        OfficeDrawingShape cmykShape = Assert.Single(drawing.Shapes, item =>
            item.Shape.Kind == OfficeShapeKind.Rectangle &&
            item.Shape.FillColor == OfficeColor.FromRgb(237, 28, 36));
        Assert.Null(cmykShape.Shape.StrokeColor);
    }

    [Fact]
    public void RenderPage_ProjectsResourceColorSpaceAliases() {
        byte[] pdf = BuildSingleStreamPdf(
            """
            /CsRgb cs
            0.1 0.2 0.3 sc
            /CsGray CS
            0.5 SC
            2 w
            40 80 80 40 re
            B
            """,
            "<< /ColorSpace << /CsRgb /DeviceRGB /CsGray [/DeviceGray] >> >>");

        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);

        OfficeDrawingShape shape = Assert.Single(drawing.Shapes, item =>
            item.Shape.Kind == OfficeShapeKind.Rectangle &&
            item.Shape.FillColor == OfficeColor.FromRgb(26, 51, 76));
        Assert.Equal(OfficeColor.FromRgb(128, 128, 128), shape.Shape.StrokeColor);
        Assert.Equal(2D, shape.Shape.StrokeWidth);
    }

    [Fact]
    public void RenderPage_ProjectsCalibratedAndIccColorSpacesThroughManagedConversion() {
        byte[] pdf = BuildSingleStreamPdf(
            """
            /CsCal cs
            0.1 0.2 0.3 scn
            40 80 70 40 re
            f
            /CsIcc cs
            0.8 0.1 0.2 scn
            130 80 70 40 re
            f
            """,
            "<< /ColorSpace << /CsCal [/CalRGB << /WhitePoint [0.9642 1 0.8249] /Gamma [2.2 1.8 1.4] /Matrix [0.7 0.2 0.1 0.1 0.8 0.1 0.2 0.1 0.7] >>] /CsIcc [/ICCBased 5 0 R] >> >>",
            "5 0 obj\n<< /N 3 /Length 0 >>\nstream\n\nendstream\nendobj");

        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);
        PdfPageRenderResult result = Assert.Single(PdfPageImageRenderer.RenderPages(
            pdf,
            options: new PdfImageExportOptions { Format = global::OfficeIMO.OfficeImageExportFormat.Svg }));

        OfficeColor calibrated = OfficeColorSpaceConverter.FromCalibratedRgb(
            0.1D, 0.2D, 0.3D,
            0.9642D, 1D, 0.8249D,
            new[] { 2.2D, 1.8D, 1.4D },
            new[] { 0.7D, 0.2D, 0.1D, 0.1D, 0.8D, 0.1D, 0.2D, 0.1D, 0.7D });
        Assert.Contains(drawing.Shapes, item => item.Shape.FillColor == calibrated);
        Assert.NotEqual(OfficeColorSpaceConverter.FromCalibratedRgb(0.1D, 0.2D, 0.3D, 0.9505D, 1D, 1.089D), calibrated);
        Assert.Contains(drawing.Shapes, item => item.Shape.FillColor == OfficeColor.FromRgb(204, 26, 51));
        Assert.DoesNotContain(result.CapabilityDiagnostics, diagnostic => diagnostic.Code == "render.resource.colorspace-unsupported");
        Assert.Contains(result.CapabilityDiagnostics, diagnostic => diagnostic.Code == PdfRenderCapabilities.IccColorSpaceId && diagnostic.Subject == "CsIcc");
    }

    [Fact]
    public void RenderPage_ProjectsLabColorSpaceToSrgb() {
        byte[] pdf = BuildSingleStreamPdf(
            """
            /CsLab cs
            53.24 80.09 67.2 scn
            40 80 100 40 re
            f
            """,
            "<< /ColorSpace << /CsLab [/Lab << /WhitePoint [0.9642 1 0.8249] /Range [-128 127 -128 127] >>] >> >>");

        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);

        OfficeColor color = Assert.Single(drawing.Shapes).Shape.FillColor!.Value;
        Assert.InRange(color.R, 245, 255);
        Assert.InRange(color.G, 0, 15);
        Assert.InRange(color.B, 0, 15);
    }

    [Fact]
    public void RenderPage_ProjectsAxialShadingResourceAsLinearGradient() {
        byte[] pdf = BuildSingleStreamPdf(
            """
            20 80 120 40 re
            W
            n
            /Sh1 sh
            """,
            "<< /Shading << /Sh1 5 0 R >> >>",
            "5 0 obj\n<< /ShadingType 2 /ColorSpace /DeviceRGB /Coords [20 80 140 80] /Function << /FunctionType 2 /Domain [0 1] /C0 [1 0 0] /C1 [0 0 1] /N 1 >> /Extend [true true] >>\nendobj");

        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);
        byte[] svg = PdfPageImageRenderer.RenderPageAsSvg(pdf);
        byte[] png = PdfPageImageRenderer.RenderPageAsPng(pdf);

        OfficeDrawingShape shape = Assert.Single(drawing.Shapes, item => item.Shape.FillGradient != null);
        Assert.Equal(20D, shape.X);
        Assert.Equal(80D, shape.Y);
        Assert.Equal(120D, shape.Shape.Width);
        Assert.Equal(40D, shape.Shape.Height);
        Assert.NotNull(shape.Shape.ClipPath);
        OfficeLinearGradient gradient = shape.Shape.FillGradient!;
        Assert.Equal(0D, gradient.StartX);
        Assert.Equal(1D, gradient.EndX);
        Assert.Equal(OfficeColor.Red, gradient.Stops[0].Color);
        Assert.Equal(OfficeColor.Blue, gradient.Stops[1].Color);

        string svgText = Encoding.UTF8.GetString(svg);
        Assert.Contains("<linearGradient", svgText, StringComparison.Ordinal);
        Assert.True(OfficePngReader.TryDecode(png, out OfficeRasterImage? raster));
        Assert.NotNull(raster);
        OfficeColor leftPixel = raster!.GetPixel(28, 100);
        OfficeColor rightPixel = raster.GetPixel(132, 100);
        Assert.True(leftPixel.R > leftPixel.B);
        Assert.True(rightPixel.B > rightPixel.R);
    }

    [Theory]
    [InlineData("")]
    [InlineData("/Extend [false false]")]
    public void RenderPage_LeavesUnextendedAxialShadingEndsUnpainted(string extendEntry) {
        byte[] pdf = BuildSingleStreamPdf(
            "/Sh1 sh",
            "<< /Shading << /Sh1 5 0 R >> >>",
            "5 0 obj\n<< /ShadingType 2 /ColorSpace /DeviceRGB /Coords [20 80 140 80] /Function << /FunctionType 2 /Domain [0 1] /C0 [1 0 0] /C1 [0 0 1] /N 1 >> " + extendEntry + " >>\nendobj");

        PdfPageRenderResult result = Assert.Single(PdfPageImageRenderer.RenderPages(pdf));
        Assert.True(OfficePngReader.TryDecode(PdfPageImageRenderer.RenderPageAsPng(pdf), out OfficeRasterImage? raster));

        // ISO 32000-1, 8.7.4.5.3: without Extend the shading paints only between the axis endpoints.
        Assert.DoesNotContain(result.CapabilityDiagnostics, diagnostic => diagnostic.Code == PdfRenderCapabilities.UnsupportedShadingId);
        OfficeColor before = raster!.GetPixel(10, 100), inside = raster.GetPixel(80, 100), after = raster.GetPixel(170, 100);
        Assert.True(before.R > 240 && before.G > 240 && before.B > 240, before.ToString());
        Assert.True(after.R > 240 && after.G > 240 && after.B > 240, after.ToString());
        Assert.True(inside.R > 60 && inside.B > 60 && inside.G < 40, inside.ToString());
    }

    [Fact]
    public void RenderPage_ClipsType2ShadingEndpointsToDeclaredRange() {
        byte[] pdf = BuildSingleStreamPdf(
            "20 80 120 40 re\nW\nn\n/Sh1 sh",
            "<< /Shading << /Sh1 5 0 R >> >>",
            "5 0 obj\n<< /ShadingType 2 /ColorSpace /DeviceRGB /Coords [20 80 140 80] /Function << /FunctionType 2 /Domain [0 1] /Range [0 1 0 1 0 1] /C0 [2 -1 0] /C1 [0 0 3] /N 1 >> /Extend [true true] >>\nendobj");

        OfficeLinearGradient gradient = Assert.Single(PdfPageImageRenderer.RenderPage(pdf).Shapes).Shape.FillGradient!;

        Assert.Equal(OfficeColor.Red, gradient.Stops[0].Color);
        Assert.Equal(OfficeColor.Blue, gradient.Stops[gradient.Stops.Count - 1].Color);
        Assert.True(gradient.Stops.Count > 2);
    }

    [Fact]
    public void RenderPage_DiagnosesInvokedIccShadingAndFailsNoLossPolicy() {
        byte[] pdf = BuildSingleStreamPdf(
            "20 80 120 40 re\nW\nn\n/Sh1 sh",
            "<< /Shading << /Sh1 5 0 R >> >>",
            "5 0 obj\n<< /ShadingType 2 /ColorSpace [/ICCBased 6 0 R] /Coords [20 80 140 80] /Function << /FunctionType 2 /Domain [0 1] /C0 [1 0 0] /C1 [0 0 1] /N 1 >> >>\nendobj",
            "6 0 obj\n<< /N 3 /Length 0 >>\nstream\n\nendstream\nendobj");

        PdfReadPage page = PdfReadDocument.Open(pdf).Pages[0];
        OfficeImageExportResult result = page.ToImage();

        Assert.Contains(result.Diagnostics, diagnostic => diagnostic.Code == PdfRenderCapabilities.IccColorSpaceId);
        Assert.Throws<OfficeConversionException>(() => page.ToImage(
            new PdfImageExportOptions { LossPolicy = OfficeLossPolicy.Fail }));
    }

    [Fact]
    public void RenderPage_RejectsMalformedInvokedShadingFunctionAndFailsNoLossPolicy() {
        byte[] pdf = BuildSingleStreamPdf(
            "/Sh1 sh",
            "<< /Shading << /Sh1 5 0 R >> >>",
            "5 0 obj\n<< /ShadingType 2 /ColorSpace /DeviceRGB /Coords [20 80 140 80] /Function << /FunctionType 2 /C0 [1 0 0] /C1 [0 0 1] /N 1 >> >>\nendobj");

        PdfReadPage page = PdfReadDocument.Open(pdf).Pages[0];
        OfficeImageExportResult result = page.ToImage();

        Assert.Contains(result.Diagnostics, diagnostic => diagnostic.Code == PdfRenderCapabilities.UnsupportedShadingId);
        Assert.Throws<OfficeConversionException>(() => page.ToImage(
            new PdfImageExportOptions { LossPolicy = OfficeLossPolicy.Fail }));
    }

    [Fact]
    public void RenderPage_PreservesStitchedShadingFunctionsAsMultipleGradientStops() {
        byte[] pdf = BuildSingleStreamPdf(
            """
            20 80 120 40 re
            W
            n
            /Sh1 sh
            """,
            "<< /Shading << /Sh1 5 0 R >> >>",
            "5 0 obj\n<< /ShadingType 2 /ColorSpace /DeviceRGB /Coords [20 80 140 80] /Function << /FunctionType 3 /Domain [0 1] /Functions [6 0 R 7 0 R] /Bounds [0.5] /Encode [0 1 0 1] >> /Extend [true true] >>\nendobj",
            "6 0 obj\n<< /FunctionType 2 /Domain [0 1] /C0 [1 0 0] /C1 [0 1 0] /N 1 >>\nendobj",
            "7 0 obj\n<< /FunctionType 2 /Domain [0 1] /C0 [0 1 0] /C1 [0 0 1] /N 1 >>\nendobj");

        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);

        OfficeLinearGradient gradient = Assert.Single(drawing.Shapes).Shape.FillGradient!;
        Assert.Equal(3, gradient.Stops.Count);
        Assert.Equal(OfficeColor.Red, gradient.Stops[0].Color);
        Assert.Equal(0.5D, gradient.Stops[1].Offset, 3);
        Assert.Equal(OfficeColor.Lime, gradient.Stops[1].Color);
        Assert.Equal(OfficeColor.Blue, gradient.Stops[2].Color);
    }

    [Fact]
    public void RenderPage_UsesExplicitCmykShadingFunctionColors() {
        byte[] pdf = BuildSingleStreamPdf(
            """
            20 80 120 40 re
            W
            n
            /Sh1 sh
            """,
            "<< /Shading << /Sh1 5 0 R >> >>",
            "5 0 obj\n<< /ShadingType 2 /ColorSpace /DeviceCMYK /Coords [20 80 140 80] /Function << /FunctionType 2 /Domain [0 1] /C0 [0 0 0 0] /C1 [1 1 1 1] /N 1 >> /Extend [true true] >>\nendobj");

        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);

        OfficeDrawingShape shape = Assert.Single(drawing.Shapes, item => item.Shape.FillGradient != null);
        OfficeLinearGradient gradient = shape.Shape.FillGradient!;
        Assert.Equal(OfficeColor.White, gradient.Stops[0].Color);
        Assert.Equal(OfficeColor.Black, gradient.Stops[gradient.Stops.Count - 1].Color);
    }

    [Fact]
    public void RenderPage_ProjectsShadingPatternFillAsLinearGradient() {
        byte[] pdf = BuildSingleStreamPdf(
            """
            /Pattern cs
            /P1 scn
            20 80 120 40 re
            f
            """,
            "<< /Pattern << /P1 5 0 R >> >>",
            "5 0 obj\n<< /Type /Pattern /PatternType 2 /Shading << /ShadingType 2 /ColorSpace /DeviceRGB /Coords [20 80 140 80] /Function << /FunctionType 2 /Domain [0 1] /C0 [1 0 0] /C1 [0 0 1] /N 1 >> /Extend [true true] >> >>\nendobj");

        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);
        byte[] svg = PdfPageImageRenderer.RenderPageAsSvg(pdf);
        byte[] png = PdfPageImageRenderer.RenderPageAsPng(pdf);

        OfficeDrawingShape shape = Assert.Single(drawing.Shapes, item => item.Shape.FillGradient != null);
        Assert.Equal(20D, shape.X);
        Assert.Equal(80D, shape.Y);
        Assert.Equal(120D, shape.Shape.Width);
        Assert.Equal(40D, shape.Shape.Height);
        Assert.Null(shape.Shape.FillColor);
        OfficeLinearGradient gradient = shape.Shape.FillGradient!;
        Assert.Equal(0D, gradient.StartX);
        Assert.Equal(1D, gradient.EndX);
        Assert.Equal(OfficeColor.Red, gradient.Stops[0].Color);
        Assert.Equal(OfficeColor.Blue, gradient.Stops[1].Color);

        string svgText = Encoding.UTF8.GetString(svg);
        Assert.Contains("<linearGradient", svgText, StringComparison.Ordinal);
        Assert.True(OfficePngReader.TryDecode(png, out OfficeRasterImage? raster));
        OfficeColor leftPixel = raster!.GetPixel(28, 100);
        OfficeColor rightPixel = raster.GetPixel(132, 100);
        Assert.True(leftPixel.R > leftPixel.B);
        Assert.True(rightPixel.B > rightPixel.R);
    }

    [Fact]
    public void RenderPage_UsesBezierControlsForShadingPatternBounds() {
        byte[] pdf = BuildSingleStreamPdf(
            """
            /Pattern cs
            /P1 scn
            20 40 m
            20 120 140 120 140 40 c
            140 30 l
            20 30 l
            h
            f
            """,
            "<< /Pattern << /P1 5 0 R >> >>",
            "5 0 obj\n<< /Type /Pattern /PatternType 2 /Shading << /ShadingType 2 /ColorSpace /DeviceRGB /Coords [20 40 140 40] /Function << /FunctionType 2 /Domain [0 1] /C0 [1 0 0] /C1 [0 0 1] /N 1 >> /Extend [true true] >> >>\nendobj");

        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);

        OfficeDrawingShape shape = Assert.Single(drawing.Shapes, item => item.Shape.FillGradient != null);
        Assert.Equal(20D, shape.X);
        Assert.Equal(80D, shape.Y);
        Assert.Equal(120D, shape.Shape.Width);
        Assert.Equal(90D, shape.Shape.Height);
        Assert.NotNull(shape.Shape.FillGradient);
    }

    [Fact]
    public void RenderPage_ProjectsShadingPatternStrokeAsLinearGradient() {
        byte[] pdf = BuildSingleStreamPdf(
            """
            /Pattern CS
            /P1 SCN
            8 w
            20 80 120 40 re
            S
            """,
            "<< /Pattern << /P1 5 0 R >> >>",
            "5 0 obj\n<< /Type /Pattern /PatternType 2 /Shading << /ShadingType 2 /ColorSpace /DeviceRGB /Coords [20 80 140 80] /Function << /FunctionType 2 /Domain [0 1] /C0 [1 0 0] /C1 [0 0 1] /N 1 >> /Extend [true true] >> >>\nendobj");

        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);
        byte[] svg = PdfPageImageRenderer.RenderPageAsSvg(pdf);
        byte[] png = PdfPageImageRenderer.RenderPageAsPng(pdf);

        OfficeDrawingShape shape = Assert.Single(drawing.Shapes, item => item.Shape.StrokeGradient != null);
        Assert.Null(shape.Shape.StrokeColor);
        Assert.Equal(8D, shape.Shape.StrokeWidth);
        OfficeLinearGradient gradient = shape.Shape.StrokeGradient!;
        Assert.Equal(0D, gradient.StartX);
        Assert.Equal(1D, gradient.EndX);
        Assert.Equal(OfficeColor.Red, gradient.Stops[0].Color);
        Assert.Equal(OfficeColor.Blue, gradient.Stops[1].Color);

        string svgText = Encoding.UTF8.GetString(svg);
        Assert.Contains("<linearGradient", svgText, StringComparison.Ordinal);
        Assert.Contains("stroke=\"url(#", svgText, StringComparison.Ordinal);
        Assert.True(OfficePngReader.TryDecode(png, out OfficeRasterImage? raster));
        OfficeColor leftPixel = raster!.GetPixel(28, 80);
        OfficeColor rightPixel = raster.GetPixel(132, 80);
        Assert.True(leftPixel.R > leftPixel.B);
        Assert.True(rightPixel.B > rightPixel.R);
    }

    [Fact]
    public void RenderPage_ProjectsShadingPatternStrokeLineAsLinearGradient() {
        byte[] pdf = BuildSingleStreamPdf(
            """
            /Pattern CS
            /P1 SCN
            8 w
            20 100 m
            140 100 l
            S
            """,
            "<< /Pattern << /P1 5 0 R >> >>",
            "5 0 obj\n<< /Type /Pattern /PatternType 2 /Shading << /ShadingType 2 /ColorSpace /DeviceRGB /Coords [20 100 140 100] /Function << /FunctionType 2 /Domain [0 1] /C0 [1 0 0] /C1 [0 0 1] /N 1 >> /Extend [true true] >> >>\nendobj");

        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);
        byte[] svg = PdfPageImageRenderer.RenderPageAsSvg(pdf);
        byte[] png = PdfPageImageRenderer.RenderPageAsPng(pdf);

        OfficeDrawingShape shape = Assert.Single(drawing.Shapes, item => item.Shape.Kind == OfficeShapeKind.Line && item.Shape.StrokeGradient != null);
        Assert.Null(shape.Shape.StrokeColor);
        Assert.Equal(8D, shape.Shape.StrokeWidth);
        OfficeLinearGradient gradient = shape.Shape.StrokeGradient!;
        Assert.Equal(0D, gradient.StartX);
        Assert.Equal(1D, gradient.EndX);
        Assert.Equal(OfficeColor.Red, gradient.Stops[0].Color);
        Assert.Equal(OfficeColor.Blue, gradient.Stops[1].Color);

        string svgText = Encoding.UTF8.GetString(svg);
        Assert.Contains("<linearGradient", svgText, StringComparison.Ordinal);
        Assert.Contains("stroke=\"url(#", svgText, StringComparison.Ordinal);
        Assert.True(OfficePngReader.TryDecode(png, out OfficeRasterImage? raster));
        OfficeColor leftPixel = raster!.GetPixel(28, 100);
        OfficeColor rightPixel = raster.GetPixel(132, 100);
        Assert.True(leftPixel.R > leftPixel.B);
        Assert.True(rightPixel.B > rightPixel.R);
    }

    [Fact]
    public void RenderPage_ProjectsRadialShadingResourceAsRadialGradient() {
        byte[] pdf = BuildSingleStreamPdf(
            """
            20 40 120 120 re
            W
            n
            /Sh1 sh
            """,
            "<< /Shading << /Sh1 5 0 R >> >>",
            "5 0 obj\n<< /ShadingType 3 /ColorSpace /DeviceRGB /Coords [80 100 0 80 100 60] /Function << /FunctionType 2 /Domain [0 1] /C0 [1 0 0] /C1 [0 0 1] /N 1 >> /Extend [true true] >>\nendobj");

        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);
        byte[] svg = PdfPageImageRenderer.RenderPageAsSvg(pdf);
        byte[] png = PdfPageImageRenderer.RenderPageAsPng(pdf);

        OfficeDrawingShape shape = Assert.Single(drawing.Shapes, item => item.Shape.FillRadialGradient != null);
        Assert.Equal(20D, shape.X);
        Assert.Equal(40D, shape.Y);
        Assert.Equal(120D, shape.Shape.Width);
        Assert.Equal(120D, shape.Shape.Height);
        OfficeRadialGradient gradient = shape.Shape.FillRadialGradient!;
        Assert.Equal(0.5D, gradient.StartX);
        Assert.Equal(0.5D, gradient.StartY);
        Assert.Equal(0D, gradient.StartRadius);
        Assert.Equal(0.5D, gradient.EndX);
        Assert.Equal(0.5D, gradient.EndY);
        Assert.Equal(0.5D, gradient.EndRadius);
        Assert.Equal(OfficeColor.Red, gradient.Stops[0].Color);
        Assert.Equal(OfficeColor.Blue, gradient.Stops[1].Color);

        string svgText = Encoding.UTF8.GetString(svg);
        Assert.Contains("<radialGradient", svgText, StringComparison.Ordinal);
        Assert.True(OfficePngReader.TryDecode(png, out OfficeRasterImage? raster));
        OfficeColor centerPixel = raster!.GetPixel(80, 100);
        OfficeColor edgePixel = raster.GetPixel(138, 100);
        Assert.True(centerPixel.R > centerPixel.B);
        Assert.True(edgePixel.B > edgePixel.R);
    }

    [Fact]
    public void RenderPage_PreservesOffCanvasRadialShadingCenters() {
        byte[] pdf = BuildSingleStreamPdf(
            """
            20 40 120 120 re
            W
            n
            /Sh1 sh
            """,
            "<< /Shading << /Sh1 5 0 R >> >>",
            "5 0 obj\n<< /ShadingType 3 /ColorSpace /DeviceRGB /Coords [-20 100 0 -20 100 60] /Function << /FunctionType 2 /Domain [0 1] /C0 [1 0 0] /C1 [0 0 1] /N 1 >> /Extend [true true] >>\nendobj");

        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);

        OfficeDrawingShape shape = Assert.Single(drawing.Shapes, item => item.Shape.FillRadialGradient != null);
        OfficeRadialGradient gradient = shape.Shape.FillRadialGradient!;
        Assert.True(gradient.StartX < 0D);
        Assert.True(gradient.EndX < 0D);
        Assert.Equal(0.5D, gradient.StartY);
        Assert.Equal(0.5D, gradient.EndY);
    }

    [Fact]
    public void RenderPage_ProjectsTextFillColorFromContentStream() {
        byte[] pdf = BuildSingleStreamPdf(
            """
            BT
            /F1 18 Tf
            /CsRgb cs
            0.8 0.1 0.2 sc
            40 120 Td
            (Ruby text) Tj
            ET
            """,
            "<< /Font << /F1 << /Type /Font /Subtype /Type1 /BaseFont /Helvetica >> >> /ColorSpace << /CsRgb /DeviceRGB >> >>");

        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);

        OfficeDrawingText text = Assert.Single(drawing.Elements.OfType<OfficeDrawingText>());
        Assert.Equal("Ruby text", text.Text);
        Assert.Equal(OfficeColor.FromRgb(204, 26, 51), text.Color);
    }

    [Fact]
    public void RenderPage_DoesNotPaintInvisibleTextRenderingMode() {
        byte[] pdf = BuildSingleStreamPdf(
            """
            BT
            /F1 18 Tf
            3 Tr
            40 130 Td
            (Hidden OCR) Tj
            0 Tr
            0 -30 Td
            (Visible label) Tj
            ET
            """,
            "<< /Font << /F1 << /Type /Font /Subtype /Type1 /BaseFont /Helvetica >> >> >>");

        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);

        OfficeDrawingText text = Assert.Single(drawing.Elements.OfType<OfficeDrawingText>());
        Assert.Equal("Visible label", text.Text);
    }

    [Fact]
    public void RenderPage_ProjectsStrokeTextRenderingModeWithStrokeColorAndOpacity() {
        byte[] pdf = BuildSingleStreamPdf(
            """
            /GS1 gs
            BT
            /F1 18 Tf
            1 0 0 rg
            0 0 1 RG
            1 Tr
            40 130 Td
            (Stroke text) Tj
            ET
            """,
            "<< /Font << /F1 << /Type /Font /Subtype /Type1 /BaseFont /Helvetica >> >> /ExtGState << /GS1 5 0 R >> >>",
            "5 0 obj\n<< /Type /ExtGState /CA 0.5 /ca 0.25 >>\nendobj");

        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);
        string svg = Encoding.UTF8.GetString(PdfPageImageRenderer.RenderPageAsSvg(pdf));

        OfficeDrawingText text = Assert.Single(drawing.Elements.OfType<OfficeDrawingText>());
        Assert.Equal("Stroke text", text.Text);
        Assert.Equal(OfficeColor.FromRgba(0, 0, 255, 128), text.Color);
        Assert.Contains("#0000FF", svg, StringComparison.OrdinalIgnoreCase);
        Assert.Contains("stroke-opacity", svg, StringComparison.Ordinal);
        Assert.Contains("fill=\"none\"", svg, StringComparison.Ordinal);
    }

    [Fact]
    public void RenderPage_DoesNotPaintClipOnlyTextRenderingMode() {
        byte[] pdf = BuildSingleStreamPdf(
            """
            q
            BT
            /F1 18 Tf
            7 Tr
            40 130 Td
            (Clip only) Tj
            ET
            Q
            BT
            /F1 18 Tf
            0 Tr
            40 100 Td
            (Painted label) Tj
            ET
            """,
            "<< /Font << /F1 << /Type /Font /Subtype /Type1 /BaseFont /Helvetica >> >> >>");

        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);

        OfficeDrawingText text = Assert.Single(drawing.Elements.OfType<OfficeDrawingText>());
        Assert.Equal("Painted label", text.Text);
    }

    [Fact]
    public void RenderPage_UsesWholeIdentityHCodeSequenceForTextClippingWidth() {
        string type0Font = "5 0 obj\n<< /Type /Font /Subtype /Type0 /BaseFont /FixtureIdentity /Encoding /Identity-H /DescendantFonts [6 0 R] >>\nendobj";
        string descendant = "6 0 obj\n<< /Type /Font /Subtype /CIDFontType2 /BaseFont /FixtureIdentity /CIDSystemInfo << /Registry (Adobe) /Ordering (Identity) /Supplement 0 >> /DW 1000 /W [1 [1000]] >>\nendobj";
        string form = BuildStreamObject(7, "<< /Type /XObject /Subtype /Form /BBox [0 0 240 200] /Resources << >>", "1 0 0 rg 0 0 240 200 re f");
        byte[] pdf = BuildSingleStreamPdf(
            "BT /F0 18 Tf 7 Tr 20 100 Td <0001> Tj ET /Fm1 Do",
            "<< /Font << /F0 5 0 R >> /XObject << /Fm1 7 0 R >> >>",
            type0Font,
            descendant,
            form);

        OfficeRasterImage raster = OfficeDrawingRasterRenderer.Render(PdfPageImageRenderer.RenderPage(pdf));

        Assert.Equal(OfficeColor.Red, raster.GetPixel(24, 94));
        Assert.Equal(OfficeColor.Transparent, raster.GetPixel(50, 94));
    }

    [Theory]
    [InlineData("<0001> Tj 40 0 Td <0001> Tj")]
    [InlineData("[<0001> -1200 <0001>] TJ")]
    public void RenderPage_UnionsIdentityHTextClippingRunsAtEndTextObject(string shownText) {
        string type0Font = "5 0 obj\n<< /Type /Font /Subtype /Type0 /BaseFont /FixtureIdentity /Encoding /Identity-H /DescendantFonts [6 0 R] >>\nendobj";
        string descendant = "6 0 obj\n<< /Type /Font /Subtype /CIDFontType2 /BaseFont /FixtureIdentity /CIDSystemInfo << /Registry (Adobe) /Ordering (Identity) /Supplement 0 >> /DW 1000 /W [1 [1000]] >>\nendobj";
        string form = BuildStreamObject(7, "<< /Type /XObject /Subtype /Form /BBox [0 0 240 200] /Resources << >>", "1 0 0 rg 0 0 240 200 re f");
        byte[] pdf = BuildSingleStreamPdf(
            "BT /F0 18 Tf 7 Tr 20 100 Td " + shownText + " ET /Fm1 Do",
            "<< /Font << /F0 5 0 R >> /XObject << /Fm1 7 0 R >> >>",
            type0Font,
            descendant,
            form);

        OfficeRasterImage raster = OfficeDrawingRasterRenderer.Render(PdfPageImageRenderer.RenderPage(pdf));

        Assert.Equal(OfficeColor.Red, raster.GetPixel(24, 94));
        Assert.Equal(OfficeColor.Transparent, raster.GetPixel(48, 94));
        Assert.Equal(OfficeColor.Red, raster.GetPixel(64, 94));
    }

    [Fact]
    public void RenderPage_ProjectsRotatedTextMatrix() {
        byte[] pdf = BuildSingleStreamPdf(
            """
            BT
            /F1 18 Tf
            0 1 -1 0 120 60 Tm
            (Rotated) Tj
            ET
            """,
            "<< /Font << /F1 << /Type /Font /Subtype /Type1 /BaseFont /Helvetica >> >> >>");

        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);

        OfficeDrawingText text = Assert.Single(drawing.Elements.OfType<OfficeDrawingText>());
        Assert.Equal("Rotated", text.Text);
        Assert.Equal(-90D, text.RotationDegrees, 1);
        Assert.Equal(text.X, text.RotationCenterX, 1);
    }

    [Fact]
    public void RenderPage_AppliesPageRotationToDrawingProjection() {
        byte[] pdf = BuildSingleStreamPdfWithPageEntries(
            """
            0 0.5 0 rg
            20 40 30 50 re
            f
            """,
            "<< >>",
            "/Rotate 90");

        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);
        byte[] png = PdfPageImageRenderer.RenderPageAsPng(pdf);

        Assert.Equal(200D, drawing.Width);
        Assert.Equal(240D, drawing.Height);
        OfficeDrawingShape shape = Assert.Single(drawing.Shapes, item =>
            item.Shape.Kind == OfficeShapeKind.Rectangle &&
            item.Shape.FillColor == OfficeColor.FromRgb(0, 128, 0));
        Assert.Equal(40D, shape.X, 1);
        Assert.Equal(20D, shape.Y, 1);
        Assert.Equal(50D, shape.Shape.Width, 1);
        Assert.Equal(30D, shape.Shape.Height, 1);
        AssertPngSignature(png);
    }

    [Fact]
    public void RenderPage_ProjectsCloseFillAndStrokePathOperator() {
        byte[] pdf = BuildSingleStreamPdf("""
            0 0 1 rg
            0 G
            2 w
            40 80 m
            160 80 l
            160 120 l
            40 120 l
            b
            """);

        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);

        OfficeDrawingShape shape = Assert.Single(drawing.Shapes, item =>
            item.Shape.Kind == OfficeShapeKind.Rectangle &&
            item.Shape.FillColor == OfficeColor.FromRgb(0, 0, 255));
        Assert.Equal(OfficeColor.FromRgb(0, 0, 255), shape.Shape.FillColor);
        Assert.Equal(OfficeColor.Black, shape.Shape.StrokeColor);
        Assert.Equal(2D, shape.Shape.StrokeWidth);
    }

    [Fact]
    public void RenderPage_ProjectsVectorShapesFromFormXObjects() {
        const string formContent = """
            0 0.5 0 rg
            0 0 100 40 re
            f
            """;
        string formObject = BuildStreamObject(
            5,
            "<< /Type /XObject /Subtype /Form /BBox [0 0 100 40] /Resources << >>",
            formContent);
        byte[] pdf = BuildSingleStreamPdf(
            """
            q
            1 0 0 1 50 70 cm
            /Fm1 Do
            Q
            """,
            "<< /XObject << /Fm1 5 0 R >> >>",
            formObject);

        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);

        OfficeDrawingShape shape = Assert.Single(drawing.Shapes, item =>
            item.Shape.Kind == OfficeShapeKind.Rectangle &&
            item.Shape.FillColor == OfficeColor.FromRgb(0, 128, 0));
        Assert.Equal(50D, shape.X, 1);
        Assert.Equal(90D, shape.Y, 1);
        Assert.Equal(100D, shape.Shape.Width, 1);
        Assert.Equal(40D, shape.Shape.Height, 1);
    }

    [Fact]
    public void RenderPage_ClipsFormXObjectVectorContentToBoundingBox() {
        const string formContent = """
            1 0 0 rg
            0 0 100 40 re
            f
            """;
        string formObject = BuildStreamObject(
            5,
            "<< /Type /XObject /Subtype /Form /BBox [0 0 40 40] /Resources << >>",
            formContent);
        byte[] pdf = BuildSingleStreamPdf(
            """
            q
            1 0 0 1 50 70 cm
            /Fm1 Do
            Q
            """,
            "<< /XObject << /Fm1 5 0 R >> >>",
            formObject);

        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);
        byte[] svg = PdfPageImageRenderer.RenderPageAsSvg(pdf);
        byte[] png = PdfPageImageRenderer.RenderPageAsPng(pdf);

        OfficeDrawingShape shape = Assert.Single(drawing.Shapes, item =>
            item.Shape.Kind == OfficeShapeKind.Rectangle &&
            item.Shape.FillColor == OfficeColor.Red);
        Assert.Equal(100D, shape.Shape.Width, 1);
        Assert.NotNull(shape.Shape.ClipPath);
        Assert.Equal(OfficeClipPathKind.Rectangle, shape.Shape.ClipPath!.Kind);
        Assert.Equal(40D, shape.Shape.ClipPath.Width, 1);
        Assert.Equal(40D, shape.Shape.ClipPath.Height, 1);
        Assert.Contains("<clipPath", Encoding.UTF8.GetString(svg), StringComparison.Ordinal);

        Assert.True(OfficePngReader.TryDecode(png, out OfficeRasterImage? raster));
        OfficeColor inside = raster!.GetPixel(70, 100);
        OfficeColor outside = raster.GetPixel(120, 100);
        Assert.True(inside.R > 200 && inside.G < 80 && inside.B < 80);
        Assert.Equal(OfficeColor.White, outside);
    }

    [Fact]
    public void RenderPage_ClipsFormXObjectImageContentToBoundingBox() {
        const string formContent = """
            q
            100 0 0 40 0 0 cm
            BI
            /W 1
            /H 1
            /CS /RGB
            /BPC 8
            ID
            abc
            EI
            Q
            """;
        string formObject = BuildStreamObject(
            5,
            "<< /Type /XObject /Subtype /Form /BBox [0 0 40 40] /Resources << >>",
            formContent);
        byte[] pdf = BuildSingleStreamPdf(
            """
            q
            1 0 0 1 50 70 cm
            /Fm1 Do
            Q
            """,
            "<< /XObject << /Fm1 5 0 R >> >>",
            formObject);

        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);
        byte[] png = PdfPageImageRenderer.RenderPageAsPng(pdf);

        OfficeDrawingImage image = Assert.Single(drawing.Images);
        Assert.True(image.Projection.HasCrop);
        Assert.Equal(50D, image.Projection.X, 1);
        Assert.Equal(90D, image.Projection.Y, 1);
        Assert.Equal(40D, image.Projection.Width, 1);
        Assert.Equal(40D, image.Projection.Height, 1);
        Assert.Equal(0D, image.Projection.SourceLeft);
        Assert.Equal(0D, image.Projection.SourceTop);
        Assert.Equal(0.4D, image.Projection.SourceWidth, 3);
        Assert.Equal(1D, image.Projection.SourceHeight);

        Assert.True(OfficePngReader.TryDecode(png, out OfficeRasterImage? raster));
        OfficeColor inside = raster!.GetPixel(70, 100);
        OfficeColor outside = raster.GetPixel(120, 100);
        Assert.NotEqual(OfficeColor.White, inside);
        Assert.Equal(OfficeColor.White, outside);
    }

    [Fact]
    public void RenderPage_ClipsFormXObjectTextContentToBoundingBox() {
        const string formContent = """
            BT
            /F1 24 Tf
            0 12 Td
            (MMMMMMMM) Tj
            ET
            """;
        string formObject = BuildStreamObject(
            5,
            "<< /Type /XObject /Subtype /Form /BBox [0 0 40 40] /Resources << /Font << /F1 6 0 R >> >>",
            formContent);
        string fontObject = "6 0 obj\n<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>\nendobj";
        byte[] pdf = BuildSingleStreamPdf(
            """
            q
            1 0 0 1 50 70 cm
            /Fm1 Do
            Q
            """,
            "<< /XObject << /Fm1 5 0 R >> >>",
            formObject,
            fontObject);

        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);
        byte[] svg = PdfPageImageRenderer.RenderPageAsSvg(pdf);
        byte[] png = PdfPageImageRenderer.RenderPageAsPng(pdf);

        OfficeDrawingGroup group = Assert.Single(drawing.Elements.OfType<OfficeDrawingGroup>());
        Assert.Equal(50D, group.X, 1);
        Assert.Equal(90D, group.Y, 1);
        Assert.Equal(OfficeClipPathKind.Rectangle, group.ClipPath.Kind);
        Assert.Equal(40D, group.ClipPath.Width, 1);
        Assert.Equal(40D, group.ClipPath.Height, 1);
        Assert.Single(group.Drawing.Elements.OfType<OfficeDrawingText>());
        Assert.Contains("<clipPath", Encoding.UTF8.GetString(svg), StringComparison.Ordinal);

        Assert.True(OfficePngReader.TryDecode(png, out OfficeRasterImage? raster));
        bool hasInkInsideClip = false;
        for (int y = 90; y <= 130 && !hasInkInsideClip; y++) {
            for (int x = 50; x <= 90; x++) {
                if (raster!.GetPixel(x, y) != OfficeColor.White) {
                    hasInkInsideClip = true;
                    break;
                }
            }
        }

        OfficeColor outside = raster!.GetPixel(105, 105);
        Assert.True(hasInkInsideClip);
        Assert.Equal(OfficeColor.White, outside);
    }

    [Fact]
    public void RenderPage_AppliesPathClipToTextContent() {
        byte[] pdf = BuildSingleStreamPdf(
            """
            20 60 m
            140 60 l
            80 160 l
            h
            W
            n
            BT
            /F1 48 Tf
            20 90 Td
            (WWWWWW) Tj
            ET
            """,
            "<< /Font << /F1 5 0 R >> >>",
            "5 0 obj\n<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica-Bold >>\nendobj");

        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);
        byte[] svg = PdfPageImageRenderer.RenderPageAsSvg(pdf);
        byte[] png = PdfPageImageRenderer.RenderPageAsPng(pdf);

        OfficeDrawingGroup group = Assert.Single(drawing.Elements.OfType<OfficeDrawingGroup>());
        Assert.Equal(OfficeClipPathKind.Path, group.ClipPath.Kind);
        Assert.Equal(OfficeFillRule.NonZero, group.ClipPath.FillRule);
        Assert.Single(group.Drawing.Elements.OfType<OfficeDrawingText>());
        Assert.Contains("<clipPath", Encoding.UTF8.GetString(svg), StringComparison.Ordinal);

        Assert.True(OfficePngReader.TryDecode(png, out OfficeRasterImage? raster));
        bool hasInkInsideClip = false;
        for (int y = 75; y <= 125 && !hasInkInsideClip; y++) {
            for (int x = 65; x <= 115; x++) {
                if (raster!.GetPixel(x, y) != OfficeColor.White) {
                    hasInkInsideClip = true;
                    break;
                }
            }
        }

        OfficeColor outside = raster!.GetPixel(45, 75);
        Assert.True(hasInkInsideClip);
        Assert.Equal(OfficeColor.White, outside);
    }

    [Fact]
    public void RenderPage_ProjectsGeneratedExtGStateOpacity() {
        var rectangle = OfficeShape.Rectangle(120, 40);
        rectangle.FillColor = OfficeColor.FromRgb(204, 238, 255);
        rectangle.StrokeColor = OfficeColor.FromRgb(0, 64, 128);
        rectangle.StrokeWidth = 2D;
        rectangle.FillOpacity = 0.35D;
        rectangle.StrokeOpacity = 0.75D;

        byte[] pdf = PdfDocument.Create()
            .Shape(rectangle)
            .ToBytes();

        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);

        OfficeRasterImage raster = OfficeDrawingRasterRenderer.Render(drawing, background: OfficeColor.White);
        List<OfficeColor> colors = Enumerable.Range(0, raster.Height)
            .SelectMany(y => Enumerable.Range(0, raster.Width).Select(x => raster.GetPixel(x, y))).Distinct().ToList();
        // White paper with 35 percent of the fill, and with 75 percent of the stroke that replaces the fill under it.
        Assert.Contains(colors, color => IsNear(color, 237, 249, 255));
        Assert.Contains(colors, color => IsNear(color, 64, 112, 160));

        static bool IsNear(OfficeColor color, int red, int green, int blue) =>
            Math.Abs(color.R - red) <= 1 && Math.Abs(color.G - green) <= 1 && Math.Abs(color.B - blue) <= 1;
    }

    [Fact]
    public void RenderPage_AppliesExtGStateStrokeStyle() {
        byte[] pdf = BuildSingleStreamPdf(
            """
            /GS1 gs
            0 0 1 RG
            20 100 m
            140 100 l
            S
            """,
            "<< /ExtGState << /GS1 5 0 R >> >>",
            "5 0 obj\n<< /Type /ExtGState /LW 6 /LC 1 /LJ 2 /D [[8 3] 0] /CA 0.6 >>\nendobj");

        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);

        OfficeDrawingShape shape = Assert.Single(drawing.Shapes, item =>
            item.Shape.Kind == OfficeShapeKind.Line &&
            item.Shape.StrokeColor == OfficeColor.Blue);
        Assert.Equal(6D, shape.Shape.StrokeWidth);
        Assert.Equal(OfficeStrokeDashStyle.Dash, shape.Shape.StrokeDashStyle);
        Assert.Equal(OfficeStrokeLineCap.Round, shape.Shape.StrokeLineCap);
        Assert.Equal(OfficeStrokeLineJoin.Bevel, shape.Shape.StrokeLineJoin);
        Assert.Equal(0.6D, shape.Shape.StrokeOpacity);
    }

    [Fact]
    public void RenderPage_PreservesGeneratedLineEndpoints() {
        byte[] pdf = PdfDocument.Create()
            .Line(
                90,
                0,
                0,
                30,
                strokeColor: global::OfficeIMO.OfficeColor.FromRgb(16, 96, 48),
                strokeWidth: 3,
                strokeDashStyle: OfficeStrokeDashStyle.Dash,
                strokeLineCap: OfficeStrokeLineCap.Square,
                strokeLineJoin: OfficeStrokeLineJoin.Bevel)
            .ToBytes();

        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);

        OfficeDrawingShape shape = Assert.Single(drawing.Shapes, item =>
            item.Shape.Kind == OfficeShapeKind.Line &&
            item.Shape.StrokeColor == OfficeColor.FromRgb(16, 96, 48));
        Assert.Equal(3D, shape.Shape.StrokeWidth);
        Assert.Equal(OfficeStrokeDashStyle.Dash, shape.Shape.StrokeDashStyle);
        Assert.Equal(OfficeStrokeLineCap.Square, shape.Shape.StrokeLineCap);
        Assert.Equal(OfficeStrokeLineJoin.Bevel, shape.Shape.StrokeLineJoin);
        Assert.Equal(2, shape.Shape.Points.Count);
        Assert.True(shape.Shape.Points[0].X > shape.Shape.Points[1].X);
        Assert.True(shape.Shape.Points[0].Y < shape.Shape.Points[1].Y);
    }

    [Fact]
    public void RenderPage_ProjectsGeneratedBezierPaths() {
        var ellipse = OfficeShape.Ellipse(80, 40);
        ellipse.FillColor = OfficeColor.FromRgb(245, 250, 255);
        ellipse.StrokeColor = OfficeColor.FromRgb(15, 98, 160);
        ellipse.StrokeWidth = 2D;

        byte[] pdf = PdfDocument.Create()
            .Shape(ellipse)
            .ToBytes();

        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);

        OfficeDrawingShape shape = Assert.Single(drawing.Shapes, item =>
            item.Shape.Kind == OfficeShapeKind.Path &&
            item.Shape.FillColor == OfficeColor.FromRgb(245, 250, 255));
        Assert.Equal(OfficeColor.FromRgb(15, 98, 160), shape.Shape.StrokeColor);
        Assert.Equal(2D, shape.Shape.StrokeWidth);
        Assert.Contains(shape.Shape.PathCommands, command => command.Kind == OfficePathCommandKind.CubicBezierTo);
    }

    [Fact]
    public void RenderPage_PreservesPdfPathFillRules() {
        const string sameWindingNestedPath = """
            1 0 0 rg
            20 20 m
            140 20 l
            140 140 l
            20 140 l
            h
            60 60 m
            100 60 l
            100 100 l
            60 100 l
            h
            """;
        byte[] nonZeroPdf = BuildSingleStreamPdf(sameWindingNestedPath + "\nf");
        byte[] evenOddPdf = BuildSingleStreamPdf(sameWindingNestedPath + "\nf*");

        OfficeDrawing nonZeroDrawing = PdfPageImageRenderer.RenderPage(nonZeroPdf);
        OfficeDrawing evenOddDrawing = PdfPageImageRenderer.RenderPage(evenOddPdf);
        byte[] evenOddSvg = PdfPageImageRenderer.RenderPageAsSvg(evenOddPdf);
        byte[] nonZeroPng = PdfPageImageRenderer.RenderPageAsPng(nonZeroPdf);
        byte[] evenOddPng = PdfPageImageRenderer.RenderPageAsPng(evenOddPdf);

        OfficeDrawingShape nonZeroShape = Assert.Single(nonZeroDrawing.Shapes);
        OfficeDrawingShape evenOddShape = Assert.Single(evenOddDrawing.Shapes);
        Assert.Equal(OfficeFillRule.NonZero, nonZeroShape.Shape.FillRule);
        Assert.Equal(OfficeFillRule.EvenOdd, evenOddShape.Shape.FillRule);
        Assert.Contains("fill-rule=\"evenodd\"", Encoding.UTF8.GetString(evenOddSvg), StringComparison.Ordinal);

        Assert.True(OfficePngReader.TryDecode(nonZeroPng, out OfficeRasterImage? nonZeroRaster));
        Assert.True(OfficePngReader.TryDecode(evenOddPng, out OfficeRasterImage? evenOddRaster));
        OfficeColor nonZeroCenter = nonZeroRaster!.GetPixel(80, 120);
        OfficeColor evenOddCenter = evenOddRaster!.GetPixel(80, 120);
        Assert.True(nonZeroCenter.R > 240 && nonZeroCenter.G < 20 && nonZeroCenter.B < 20);
        Assert.True(evenOddCenter.R > 240 && evenOddCenter.G > 240 && evenOddCenter.B > 240);
    }

    [Fact]
    public void RenderPage_ClosesCurrentSubpathAfterAbandonedMove() {
        byte[] pdf = BuildSingleStreamPdf("""
            1 0 0 rg
            1000 1000 m
            20 20 m
            80 20 l
            80 80 l
            20 80 l
            h
            f
            """);

        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);
        byte[] png = PdfPageImageRenderer.RenderPageAsPng(pdf);

        OfficeDrawingShape shape = Assert.Single(drawing.Shapes);
        Assert.Equal(20D, shape.X, 1);
        Assert.Equal(120D, shape.Y, 1);
        Assert.Equal(60D, shape.Shape.Width, 1);
        Assert.Equal(60D, shape.Shape.Height, 1);
        Assert.True(OfficePngReader.TryDecode(png, out OfficeRasterImage? raster));
        OfficeColor center = raster!.GetPixel(50, 150);
        Assert.True(center.R > 240 && center.G < 20 && center.B < 20);
    }

    [Fact]
    public void RenderPage_ProjectsGeneratedShapeClipPath() {
        var rectangle = OfficeShape.Rectangle(90, 40);
        rectangle.FillColor = OfficeColor.WhiteSmoke;
        rectangle.StrokeColor = OfficeColor.SteelBlue;
        rectangle.StrokeWidth = 1.5D;
        rectangle.ClipPath = OfficeClipPath.Rectangle(45, 20);

        byte[] pdf = PdfDocument.Create(new PdfCreateOptions {
                PageSetup = {
                    Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(220), global::OfficeIMO.OfficeLength.Points(160)),
                    Margins = { Left = global::OfficeIMO.OfficeLength.Points(30), Right = global::OfficeIMO.OfficeLength.Points(30), Top = global::OfficeIMO.OfficeLength.Points(30), Bottom = global::OfficeIMO.OfficeLength.Points(30) }
                }
            })
            .Shape(rectangle)
            .ToBytes();

        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);

        OfficeDrawingShape shape = Assert.Single(drawing.Shapes, item =>
            item.Shape.Kind == OfficeShapeKind.Rectangle &&
            item.Shape.FillColor == OfficeColor.WhiteSmoke);
        Assert.NotNull(shape.Shape.ClipPath);
        Assert.Equal(OfficeClipPathKind.Rectangle, shape.Shape.ClipPath!.Kind);
        Assert.Equal(45D, shape.Shape.ClipPath.Width);
        Assert.Equal(20D, shape.Shape.ClipPath.Height);
    }

    [Fact]
    public void RenderPage_ProjectsGeneratedImageClipPathAsCroppedProjection() {
        byte[] pdf = PdfDocument.Create(new PdfCreateOptions {
                PageSetup = {
                    Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(220), global::OfficeIMO.OfficeLength.Points(160)),
                    Margins = { Left = global::OfficeIMO.OfficeLength.Points(30), Right = global::OfficeIMO.OfficeLength.Points(30), Top = global::OfficeIMO.OfficeLength.Points(30), Bottom = global::OfficeIMO.OfficeLength.Points(30) }
                }
            })
            .Image(PdfPngTestImages.CreateRgbPng(2, 2), 24, 24, clipPath: OfficeClipPath.Rectangle(12, 12))
            .ToBytes();

        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);
        byte[] svg = PdfPageImageRenderer.RenderPageAsSvg(pdf);

        OfficeDrawingImage image = Assert.Single(drawing.Images);
        Assert.True(image.Projection.HasCrop);
        Assert.Equal(12D, image.Projection.Width);
        Assert.Equal(12D, image.Projection.Height);
        Assert.Equal(0D, image.Projection.SourceLeft);
        Assert.Equal(0D, image.Projection.SourceTop);
        Assert.Equal(0.5D, image.Projection.SourceWidth);
        Assert.Equal(0.5D, image.Projection.SourceHeight);
        Assert.Contains("<clipPath", Encoding.UTF8.GetString(svg), StringComparison.Ordinal);
    }

    [Fact]
    public void RenderPage_CropsImageXObjectAtPageEdge() {
        byte[] pdf = BuildSingleStreamPdfWithBinaryImageXObject(
            CompressWithDeflate(new byte[] { 0, 255, 0 }),
            colorSpace: "/DeviceRGB",
            imageWidth: 1,
            contentStream: """
                q
                80 0 0 80 200 60 cm
                /Im1 Do
                Q
                """);

        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);

        OfficeDrawingImage image = Assert.Single(drawing.Images);
        Assert.True(image.Projection.HasCrop);
        Assert.Equal(200D, image.Projection.X);
        Assert.Equal(60D, image.Projection.Y);
        Assert.Equal(40D, image.Projection.Width);
        Assert.Equal(80D, image.Projection.Height);
        Assert.Equal(0D, image.Projection.SourceLeft);
        Assert.Equal(0.5D, image.Projection.SourceWidth);
    }

    [Fact]
    public void RenderPage_IntersectsSuccessiveRectangleClipsForImageXObject() {
        byte[] pdf = BuildSingleStreamPdfWithBinaryImageXObject(
            CompressWithDeflate(new byte[] { 0, 255, 0 }),
            colorSpace: "/DeviceRGB",
            imageWidth: 1,
            contentStream: """
                0 0 100 100 re
                W
                n
                40 0 100 100 re
                W
                n
                q
                100 0 0 100 0 0 cm
                /Im1 Do
                Q
                """);

        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);

        OfficeDrawingImage image = Assert.Single(drawing.Images);
        Assert.True(image.Projection.HasCrop);
        Assert.Equal(40D, image.Projection.X);
        Assert.Equal(100D, image.Projection.Y);
        Assert.Equal(60D, image.Projection.Width);
        Assert.Equal(100D, image.Projection.Height);
        Assert.Equal(0.4D, image.Projection.SourceLeft);
        Assert.Equal(0.6D, image.Projection.SourceWidth);
    }

    [Fact]
    public void RenderPage_CarriesCallerClipIntoFormXObjectVectorContent() {
        string formObject = BuildStreamObject(
            5,
            "<< /Type /XObject /Subtype /Form /BBox [0 0 100 100] /Resources << >>",
            """
            1 0 0 rg
            0 0 100 100 re
            f
            """);
        byte[] pdf = BuildSingleStreamPdf(
            """
            20 20 40 40 re
            W
            n
            q
            /Fm1 Do
            Q
            """,
            "<< /XObject << /Fm1 5 0 R >> >>",
            formObject);

        byte[] png = PdfPageImageRenderer.RenderPageAsPng(pdf);

        Assert.True(OfficePngReader.TryDecode(png, out OfficeRasterImage? raster));
        OfficeColor clippedInside = raster!.GetPixel(30, 150);
        OfficeColor clippedOutside = raster.GetPixel(10, 110);
        Assert.True(clippedInside.R > 240 && clippedInside.G < 20 && clippedInside.B < 20);
        Assert.True(clippedOutside.R > 240 && clippedOutside.G > 240 && clippedOutside.B > 240);
    }

    [Fact]
    public void RenderPage_AppliesPathClipToImageXObject() {
        byte[] pdf = BuildSingleStreamPdfWithBinaryImageXObject(
            CompressWithDeflate(new byte[] { 0, 255, 0 }),
            colorSpace: "/DeviceRGB",
            imageWidth: 1,
            contentStream: """
                80 40 m
                140 100 l
                80 160 l
                20 100 l
                h
                W
                n
                q
                120 0 0 120 20 40 cm
                /Im1 Do
                Q
                """);

        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);
        byte[] svg = PdfPageImageRenderer.RenderPageAsSvg(pdf);
        byte[] png = PdfPageImageRenderer.RenderPageAsPng(pdf);

        OfficeDrawingGroup group = Assert.Single(drawing.Elements.OfType<OfficeDrawingGroup>());
        Assert.Equal(OfficeClipPathKind.Path, group.ClipPath.Kind);
        Assert.Equal(OfficeFillRule.NonZero, group.ClipPath.FillRule);
        Assert.Contains("<clipPath", Encoding.UTF8.GetString(svg), StringComparison.Ordinal);
        Assert.True(OfficePngReader.TryDecode(png, out OfficeRasterImage? raster));
        OfficeColor center = raster!.GetPixel(80, 100);
        OfficeColor clippedCorner = raster.GetPixel(25, 45);
        Assert.True(center.G > 240 && center.R < 20 && center.B < 20);
        Assert.True(clippedCorner.R > 240 && clippedCorner.G > 240 && clippedCorner.B > 240);
    }

    [Fact]
    public void RenderPage_AppliesPathClipToVectorShapeWhenBoundsDiffer() {
        byte[] pdf = BuildSingleStreamPdf("""
            80 160 m
            140 100 l
            80 40 l
            20 100 l
            h
            W
            n
            1 0 0 rg
            40 40 100 120 re
            f
            """);

        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);
        byte[] svg = PdfPageImageRenderer.RenderPageAsSvg(pdf);
        byte[] png = PdfPageImageRenderer.RenderPageAsPng(pdf);

        OfficeDrawingGroup group = Assert.Single(drawing.Elements.OfType<OfficeDrawingGroup>());
        Assert.Equal(OfficeClipPathKind.Path, group.ClipPath.Kind);
        Assert.Single(group.Drawing.Elements.OfType<OfficeDrawingShape>());
        Assert.Contains("<clipPath", Encoding.UTF8.GetString(svg), StringComparison.Ordinal);

        Assert.True(OfficePngReader.TryDecode(png, out OfficeRasterImage? raster));
        OfficeColor center = raster!.GetPixel(80, 100);
        OfficeColor clippedCorner = raster.GetPixel(45, 45);
        Assert.True(center.R > 240 && center.G < 20 && center.B < 20);
        Assert.True(clippedCorner.R > 240 && clippedCorner.G > 240 && clippedCorner.B > 240);
    }

    [Fact]
    public void RenderPage_DoesNotWidenUnsupportedConcavePathClipIntersections() {
        byte[] pdf = BuildSingleStreamPdf("""
            40 40 m
            120 40 l
            120 160 l
            40 160 l
            h
            W
            n
            20 20 m
            140 20 l
            140 60 l
            60 60 l
            60 140 l
            20 140 l
            h
            W
            n
            1 0 0 rg
            0 0 160 200 re
            f
            """);

        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);
        byte[] png = PdfPageImageRenderer.RenderPageAsPng(pdf);

        Assert.Empty(drawing.Elements.OfType<OfficeDrawingShape>());
        Assert.True(OfficePngReader.TryDecode(png, out OfficeRasterImage? raster));
        OfficeColor previouslyWidenedPixel = raster!.GetPixel(100, 100);
        Assert.True(previouslyWidenedPixel.R > 240 && previouslyWidenedPixel.G > 240 && previouslyWidenedPixel.B > 240);
    }

    [Fact]
    public void RenderPage_AppliesBezierPathClipToImageXObject() {
        byte[] pdf = BuildSingleStreamPdfWithBinaryImageXObject(
            CompressWithDeflate(new byte[] { 0, 255, 0 }),
            colorSpace: "/DeviceRGB",
            imageWidth: 1,
            contentStream: """
                80 40 m
                113.137 40 140 66.863 140 100 c
                140 133.137 113.137 160 80 160 c
                46.863 160 20 133.137 20 100 c
                20 66.863 46.863 40 80 40 c
                h
                W
                n
                q
                120 0 0 120 20 40 cm
                /Im1 Do
                Q
                """);

        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);
        byte[] svg = PdfPageImageRenderer.RenderPageAsSvg(pdf);
        byte[] png = PdfPageImageRenderer.RenderPageAsPng(pdf);

        OfficeDrawingGroup group = Assert.Single(drawing.Elements.OfType<OfficeDrawingGroup>());
        Assert.Equal(OfficeClipPathKind.Path, group.ClipPath.Kind);
        Assert.Equal(OfficeFillRule.NonZero, group.ClipPath.FillRule);
        Assert.Contains(group.ClipPath.Commands, command => command.Kind == OfficePathCommandKind.CubicBezierTo);
        Assert.Contains("<clipPath", Encoding.UTF8.GetString(svg), StringComparison.Ordinal);
        Assert.True(OfficePngReader.TryDecode(png, out OfficeRasterImage? raster));
        OfficeColor center = raster!.GetPixel(80, 100);
        OfficeColor clippedCorner = raster.GetPixel(25, 45);
        Assert.True(center.G > 240 && center.R < 20 && center.B < 20);
        Assert.True(clippedCorner.R > 240 && clippedCorner.G > 240 && clippedCorner.B > 240);
    }

    [Theory]
    [InlineData("/DA (/Helv 14 Tf 1 0 0 rg)")]
    [InlineData("/DS (font: 14pt Helvetica; color:#FF0000) /RC (<body xmlns=\"http://www.w3.org/1999/xhtml\"><p>Visible</p></body>)")]
    public void RenderPage_ShowsFreeTextWhoseBoxIsLowerThanItsFont(string style) {
        byte[] pdf = BuildSingleStreamPdfWithPageEntries("", "<< >>", "/Annots [5 0 R]",
            "5 0 obj\n<< /Type /Annot /Subtype /FreeText /Rect [50 70 150 80] /F 4 /Contents (Visible) " + style + " >>\nendobj");

        PdfPageRenderResult result = Assert.Single(PdfPageImageRenderer.RenderPages(pdf));
        OfficeRasterImage raster = OfficeRasterImageDecoder.Decode(result.Bytes!);

        Assert.Contains(OfficeColor.Red, from x in Enumerable.Range(0, raster.Width) from y in Enumerable.Range(0, raster.Height) select raster.GetPixel(x, y));
    }

    [Fact]
    public void RenderPage_ProjectsAnnotationNormalAppearanceStream() {
        string annotationObject = "5 0 obj\n<< /Type /Annot /Subtype /FreeText /Rect [50 70 150 110] /F 4 /AP << /N 6 0 R >> >>\nendobj";
        string appearanceObject = BuildStreamObject(
            6,
            "<< /Type /XObject /Subtype /Form /BBox [0 0 100 40] /Resources << >>",
            """
            1 0 0 rg
            0 0 100 40 re
            f
            """);
        byte[] pdf = BuildSingleStreamPdfWithPageEntries(
            "",
            "<< >>",
            "/Annots [5 0 R]",
            annotationObject,
            appearanceObject);

        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);

        OfficeDrawingShape shape = Assert.Single(drawing.Shapes, item =>
            item.Shape.Kind == OfficeShapeKind.Rectangle &&
            item.Shape.FillColor == OfficeColor.Red);
        Assert.Equal(50D, shape.X, 1);
        Assert.Equal(90D, shape.Y, 1);
        Assert.Equal(100D, shape.Shape.Width, 1);
        Assert.Equal(40D, shape.Shape.Height, 1);
    }

    [Fact]
    public void RenderPage_ProjectsAnnotationNormalAppearanceText() {
        string annotationObject = "5 0 obj\n<< /Type /Annot /Subtype /FreeText /Rect [50 70 170 110] /F 4 /AP << /N 6 0 R >> >>\nendobj";
        string appearanceObject = BuildStreamObject(
            6,
            "<< /Type /XObject /Subtype /Form /BBox [0 0 120 40] /Resources << /Font << /F1 8 0 R >> >>",
            """
            BT
            /F1 14 Tf
            0 0 1 rg
            10 16 Td
            (Widget Label) Tj
            ET
            """);
        string fontObject = "8 0 obj\n<< /Type /Font /Subtype /Type1 /BaseFont /Times-BoldItalic >>\nendobj";
        byte[] pdf = BuildSingleStreamPdfWithPageEntries(
            "",
            "<< >>",
            "/Annots [5 0 R]",
            annotationObject,
            appearanceObject,
            fontObject);

        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);
        byte[] svg = PdfPageImageRenderer.RenderPageAsSvg(pdf);
        byte[] png = PdfPageImageRenderer.RenderPageAsPng(pdf);

        OfficeDrawingText text = Assert.Single(drawing.Elements.OfType<OfficeDrawingText>());
        Assert.Equal("Widget Label", text.Text);
        Assert.Equal(OfficeColor.Blue, text.Color);
        Assert.Equal("Times New Roman", text.Font.FamilyName);
        Assert.True(text.Font.IsBold);
        Assert.True(text.Font.IsItalic);
        Assert.Equal(60D, text.X, 1);
        Assert.Equal(100D, text.Y, 1);
        Assert.Contains("Widget Label", Encoding.UTF8.GetString(svg), StringComparison.Ordinal);
        AssertPngSignature(png);
    }

    [Fact]
    public void RenderPage_ProjectsAnnotationNormalAppearanceInlineImage() {
        string annotationObject = "5 0 obj\n<< /Type /Annot /Subtype /FreeText /Rect [50 70 150 110] /F 4 /AP << /N 6 0 R >> >>\nendobj";
        string appearanceObject = BuildStreamObject(
            6,
            "<< /Type /XObject /Subtype /Form /BBox [0 0 100 40] /Resources << >>",
            """
            q
            20 0 0 20 10 10 cm
            BI
            /W 1
            /H 1
            /CS /RGB
            /BPC 8
            ID
            abc
            EI
            Q
            """);
        byte[] pdf = BuildSingleStreamPdfWithPageEntries(
            "",
            "<< >>",
            "/Annots [5 0 R]",
            annotationObject,
            appearanceObject);

        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);
        byte[] png = PdfPageImageRenderer.RenderPageAsPng(pdf);

        OfficeDrawingImage image = Assert.Single(drawing.Images);
        Assert.Equal("image/png", image.ContentType);
        Assert.Equal(60D, image.Projection.X, 1);
        Assert.Equal(100D, image.Projection.Y, 1);
        Assert.Equal(20D, image.Projection.Width, 1);
        Assert.Equal(20D, image.Projection.Height, 1);
        AssertPngSignature(png);
    }

    [Fact]
    public void RenderPage_ProjectsNamedWidgetNormalAppearanceState() {
        string annotationObject = "5 0 obj\n<< /Type /Annot /Subtype /Widget /Rect [50 70 150 110] /F 4 /AS /Yes /AP << /N << /Off 6 0 R /Yes 7 0 R >> >> >>\nendobj";
        string offAppearance = BuildStreamObject(6, "<< /Type /XObject /Subtype /Form /BBox [0 0 100 40] /Resources << >>", "");
        string yesAppearance = BuildStreamObject(
            7,
            "<< /Type /XObject /Subtype /Form /BBox [0 0 100 40] /Resources << >>",
            """
            0 0.6 0 rg
            0 0 100 40 re
            f
            """);
        byte[] pdf = BuildSingleStreamPdfWithPageEntries(
            "",
            "<< >>",
            "/Annots [5 0 R]",
            annotationObject,
            offAppearance,
            yesAppearance);

        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);

        OfficeDrawingShape shape = Assert.Single(drawing.Shapes, item =>
            item.Shape.Kind == OfficeShapeKind.Rectangle &&
            item.Shape.FillColor == OfficeColor.FromRgb(0, 153, 0));
        Assert.Equal(50D, shape.X, 1);
        Assert.Equal(90D, shape.Y, 1);
    }

    [Fact]
    public void RenderPage_SkipsHiddenOptionalContentLayer() {
        byte[] pdf = BuildOptionalContentPdf();

        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);

        Assert.DoesNotContain(drawing.Shapes, item => item.Shape.FillColor == OfficeColor.Red);
        Assert.Contains(drawing.Shapes, item => item.Shape.FillColor == OfficeColor.FromRgb(0, 153, 0));
        string drawingText = string.Concat(drawing.Elements.OfType<OfficeDrawingText>().Select(text => text.Text));
        Assert.DoesNotContain("Hidden", drawingText, StringComparison.Ordinal);
        Assert.Contains("Visible", drawingText, StringComparison.Ordinal);
        Assert.Empty(drawing.Images);
    }

    [Fact]
    public void RenderPage_RejectsInvalidInputs() {
        byte[] pdf = PdfDocument.Create().Paragraph(p => p.AddText("Page one")).ToBytes();

        Assert.Throws<ArgumentNullException>(() => PdfPageImageRenderer.RenderPage((byte[])null!));
        Assert.Throws<ArgumentNullException>(() => PdfPageImageRenderer.RenderPage((Stream)null!));
        Assert.Throws<ArgumentNullException>(() => PdfPageImageRenderer.RenderPage((string)null!));
        Assert.Throws<ArgumentException>(() => PdfPageImageRenderer.RenderPage(" "));
        Assert.Throws<ArgumentOutOfRangeException>(() => PdfPageImageRenderer.RenderPage(pdf, 0));
        Assert.Throws<ArgumentOutOfRangeException>(() => PdfPageImageRenderer.RenderPage(pdf, 2));
        Assert.Throws<ArgumentException>(() => PdfPageImageRenderer.RenderPage(new WriteOnlyStream()));
    }

    [Fact]
    public void IndexedPaletteLookupDropsTrailingBytesAndStopsAtItsBoundedAllowance() {
        var dictionary = new PdfDictionary();
        dictionary.Items["Filter"] = new PdfName("FlateDecode");
        // Producers commonly end a palette with a newline after the last entry.
        var paddedLookup = new PdfStream(dictionary, CompressWithDeflate(new byte[] { 1, 2, 3, 10 }));
        var oversizedLookup = new PdfStream(dictionary, CompressWithDeflate(new byte[16_384]));

        Assert.True(PdfIndexedImageNormalizer.TryReadIndexedLookupBytes(
            paddedLookup, new Dictionary<int, PdfIndirectObject>(), maxLookupBytes: 3, out byte[] palette));
        OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() =>
            PdfIndexedImageNormalizer.TryReadIndexedLookupBytes(
                oversizedLookup,
                new Dictionary<int, PdfIndirectObject>(),
                maxLookupBytes: 3,
                out _));

        Assert.Equal(new byte[] { 1, 2, 3 }, palette);
        Assert.Equal(nameof(PdfReadLimits.MaxDecodedStreamBytes), exception.LimitName);
        Assert.Equal(3 + 4_096, exception.Limit);
    }

    [Fact]
    public void ImageStreamDecoderPreservesDecodedSizeLimitFailures() {
        var dictionary = new PdfDictionary();
        dictionary.Items["Filter"] = new PdfName("FlateDecode");
        var stream = new PdfStream(dictionary, CompressWithDeflate(new byte[8]));

        OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() =>
            PdfImageStreamDecoder.TryDecode(
                stream,
                new Dictionary<int, PdfIndirectObject>(),
                out _,
                maxDecodedBytes: 4));

        Assert.Equal(nameof(PdfReadLimits.MaxDecodedStreamBytes), exception.LimitName);
        Assert.Equal(4, exception.Limit);
    }

    [Fact]
    public void ImageStreamDecoderReturnsFalseForMalformedStreamData() {
        var dictionary = new PdfDictionary();
        dictionary.Items["Filter"] = new PdfName("FlateDecode");
        var decodeParameters = new PdfDictionary();
        decodeParameters.Items["Predictor"] = new PdfNumber(12);
        decodeParameters.Items["Columns"] = new PdfNumber(4);
        dictionary.Items["DecodeParms"] = decodeParameters;
        var stream = new PdfStream(dictionary, CompressWithDeflate(new byte[] { 1, 2, 3, 4 }));

        Assert.False(PdfImageStreamDecoder.TryDecode(
            stream,
            new Dictionary<int, PdfIndirectObject>(),
            out _,
            maxDecodedBytes: 4));
    }

    [Fact]
    public void PackedImageNormalizersRejectMalformedPredictorFallbackBytes() {
        byte[] malformedPredictedPixels = Enumerable.Range(0, 64).Select(value => (byte)value).ToArray();
        byte[] encoded = CompressWithDeflate(malformedPredictedPixels);
        var decodeParameters = new PdfDictionary();
        decodeParameters.Items["Predictor"] = new PdfNumber(12);
        decodeParameters.Items["Columns"] = new PdfNumber(8);

        var maskDictionary = new PdfDictionary();
        maskDictionary.Items["ImageMask"] = new PdfBoolean(true);
        maskDictionary.Items["Filter"] = new PdfName("FlateDecode");
        maskDictionary.Items["DecodeParms"] = decodeParameters;
        var maskStream = new PdfStream(maskDictionary, encoded);

        var indexedDictionary = new PdfDictionary();
        indexedDictionary.Items["Filter"] = new PdfName("FlateDecode");
        indexedDictionary.Items["DecodeParms"] = decodeParameters;
        var indexedStream = new PdfStream(indexedDictionary, encoded);
        var indexedColorSpace = new PdfArray();
        indexedColorSpace.Items.Add(new PdfName("Indexed"));
        indexedColorSpace.Items.Add(new PdfName("DeviceRGB"));
        indexedColorSpace.Items.Add(new PdfNumber(1));
        indexedColorSpace.Items.Add(new PdfStringObj(new byte[] { 0, 0, 0, 255, 255, 255 }));
        var objects = new Dictionary<int, PdfIndirectObject>();

        Assert.False(PdfImageMaskNormalizer.TryBuildPngFile(
            8,
            1,
            maskStream,
            objects,
            PdfReadLimits.DefaultMaxDecodedStreamBytes,
            out _));
        Assert.False(PdfIndexedImageNormalizer.TryBuildPngFile(indexedColorSpace, 8, 1, 1, indexedStream, objects, PdfReadLimits.DefaultMaxDecodedStreamBytes, out _));
    }

    [Fact]
    public void RenderPageBoundsDeclaredColorSpaceResourceCount() {
        byte[] pdf = BuildSingleStreamPdf(
            "/Cs1 cs 0.5 sc 0 0 10 10 re f",
            "<< /ColorSpace << /Cs1 /DeviceGray /Cs2 /DeviceRGB >> >>");
        PdfReadDocument document = PdfReadDocument.Open(pdf, new PdfLoadOptions {
            Limits = new PdfReadLimits { MaxColorSpaceResourcesPerPage = 1 }
        });

        OfficeIMO.OfficeLimitExceededException exception = Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() =>
            document.Pages[0].ToDrawing());

        Assert.Contains("color-space resources", exception.Message, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public void CalculatorColorSpaceProgramUsesABoundedDecodeBudget() {
        string oversizedProgram = "{" + new string(' ', PdfCalculatorProgram.MaxProgramBytes) + "}";
        byte[] pdf = BuildSingleStreamPdf(
            "/Cs1 cs 0.5 sc 0 0 10 10 re f",
            "<< /ColorSpace << /Cs1 [/Separation /Spot /DeviceRGB 5 0 R] >> >>",
            BuildStreamObject(
                5,
                "<< /FunctionType 4 /Domain [0 1] /Range [0 1 0 1 0 1]",
                oversizedProgram));
        PdfReadDocument document = PdfReadDocument.Open(pdf);

        OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() =>
            document.Pages[0].ToDrawing());

        Assert.Equal(nameof(PdfReadLimits.MaxDecodedStreamBytes), exception.LimitName);
        Assert.Equal(PdfCalculatorProgram.MaxProgramBytes + 1, exception.Limit);
    }

    private static void AssertPngSignature(byte[] bytes) {
        Assert.True(bytes.Length > 8);
        Assert.Equal(137, bytes[0]);
        Assert.Equal(80, bytes[1]);
        Assert.Equal(78, bytes[2]);
        Assert.Equal(71, bytes[3]);
    }

    private static void AssertType3FallsBackWithoutNativeShapes(byte[] pdf) {
        PdfPageRenderResult result = Assert.Single(PdfPageImageRenderer.RenderPages(pdf));
        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);

        Assert.True(result.Succeeded, string.Join("; ", result.Diagnostics));
        Assert.Contains(result.CapabilityDiagnostics, diagnostic => diagnostic.Code == PdfRenderCapabilities.Type3FontSubstitutionId && diagnostic.Subject == "FType3");
        Assert.Single(drawing.Elements.OfType<OfficeDrawingText>());
        Assert.DoesNotContain(drawing.Elements, element => element is OfficeDrawingShape);
    }

    private static void AssertType3RendersOneNativeImage(byte[] pdf) {
        PdfPageRenderResult result = Assert.Single(PdfPageImageRenderer.RenderPages(pdf));
        OfficeDrawing drawing = PdfPageImageRenderer.RenderPage(pdf);

        Assert.DoesNotContain(result.CapabilityDiagnostics, diagnostic => diagnostic.Code == PdfRenderCapabilities.Type3FontSubstitutionId);
        Assert.Empty(drawing.Elements.OfType<OfficeDrawingText>());
        Assert.Single(drawing.Images);
    }

    private static byte[] BuildSingleStreamPdf(string streamContent) =>
        BuildSingleStreamPdf(streamContent, "<< >>");

    private static byte[] BuildSingleStreamPdf(string streamContent, string resources, params string[] extraObjects) =>
        BuildSingleStreamPdfWithPageEntries(streamContent, resources, string.Empty, extraObjects);

    private static byte[] BuildSingleStreamPdfWithBinaryImageXObject(
        byte[] imageStream,
        byte[]? softMaskStream = null,
        string colorSpace = "/DeviceCMYK",
        int bitsPerComponent = 8,
        int? imageWidth = null,
        string extraImageEntries = "",
        string imageFilterEntry = "/Filter /FlateDecode",
        string? contentStream = null,
        string extraResourceEntries = "",
        string softMaskExtraEntries = "",
        string softMaskFilterEntry = "/Filter /FlateDecode",
        string[]? extraObjects = null) {
        byte[] contentStreamBytes = Encoding.ASCII.GetBytes((contentStream ?? """
            q
            20 0 0 20 40 80 cm
            /Im1 Do
            Q
            """).TrimEnd('\r', '\n'));

        using var pdf = new MemoryStream();
        WriteAscii(pdf, "%PDF-1.4\n");
        WriteAscii(pdf, "1 0 obj\n<< /Type /Catalog /Pages 2 0 R >>\nendobj\n");
        WriteAscii(pdf, "2 0 obj\n<< /Type /Pages /Count 1 /Kids [3 0 R] /MediaBox [0 0 240 200] >>\nendobj\n");
        WriteAscii(pdf, "3 0 obj\n<< /Type /Page /Parent 2 0 R /Resources << /XObject << /Im1 5 0 R >>" + extraResourceEntries + " >> /Contents 4 0 R >>\nendobj\n");
        WriteAscii(pdf, "4 0 obj\n<< /Length " + contentStreamBytes.Length.ToString(System.Globalization.CultureInfo.InvariantCulture) + " >>\nstream\n");
        pdf.Write(contentStreamBytes, 0, contentStreamBytes.Length);
        WriteAscii(pdf, "\nendstream\nendobj\n");
        string softMaskReference = softMaskStream is null ? string.Empty : " /SMask 6 0 R";
        int resolvedImageWidth = imageWidth ?? (softMaskStream is null ? 2 : 1);
        string colorSpaceEntry = string.IsNullOrWhiteSpace(colorSpace) ? string.Empty : " /ColorSpace " + colorSpace;
        WriteAscii(pdf, "5 0 obj\n<< /Type /XObject /Subtype /Image /Width " + resolvedImageWidth.ToString(System.Globalization.CultureInfo.InvariantCulture) + " /Height 1" + colorSpaceEntry + " /BitsPerComponent " + bitsPerComponent.ToString(System.Globalization.CultureInfo.InvariantCulture) + " " + imageFilterEntry + softMaskReference + extraImageEntries + " /Length " + imageStream.Length.ToString(System.Globalization.CultureInfo.InvariantCulture) + " >>\nstream\n");
        pdf.Write(imageStream, 0, imageStream.Length);
        WriteAscii(pdf, "\nendstream\nendobj\n");
        if (softMaskStream is not null) {
            WriteAscii(pdf, "6 0 obj\n<< /Type /XObject /Subtype /Image /Width 1 /Height 1 /ColorSpace /DeviceGray /BitsPerComponent 8 " + softMaskFilterEntry + softMaskExtraEntries + " /Length " + softMaskStream.Length.ToString(System.Globalization.CultureInfo.InvariantCulture) + " >>\nstream\n");
            pdf.Write(softMaskStream, 0, softMaskStream.Length);
            WriteAscii(pdf, "\nendstream\nendobj\n");
        }

        if (extraObjects is not null) {
            for (int i = 0; i < extraObjects.Length; i++) {
                WriteAscii(pdf, extraObjects[i].TrimEnd('\r', '\n'));
                WriteAscii(pdf, "\n");
            }
        }

        WriteAscii(pdf, "trailer\n<< /Root 1 0 R >>\n%%EOF\n");
        return pdf.ToArray();
    }

    private static byte[] BuildSingleStreamPdfWithPageEntries(string streamContent, string resources, string pageEntries, params string[] extraObjects) {
        streamContent = streamContent.TrimEnd('\r', '\n');
        int streamLength = Encoding.ASCII.GetByteCount(streamContent);
        string pageExtra = string.IsNullOrWhiteSpace(pageEntries) ? string.Empty : " " + pageEntries.Trim();

        string[] objects = new[] {
            "%PDF-1.4",
            "1 0 obj",
            "<< /Type /Catalog /Pages 2 0 R >>",
            "endobj",
            "2 0 obj",
            "<< /Type /Pages /Count 1 /Kids [3 0 R] /MediaBox [0 0 240 200] >>",
            "endobj",
            "3 0 obj",
            "<< /Type /Page /Parent 2 0 R /Resources " + resources + " /Contents 4 0 R" + pageExtra + " >>",
            "endobj",
            "4 0 obj",
            $"<< /Length {streamLength} >>",
            "stream",
            streamContent,
            "endstream",
            "endobj"
        };
        string pdf = string.Join("\n", objects.Concat(extraObjects).Concat(new[] {
            "trailer",
            "<< /Root 1 0 R >>",
            "%%EOF"
        })) + "\n";

        return Encoding.ASCII.GetBytes(pdf);
    }

    private static byte[] BuildOptionalContentPdf() {
        string streamContent = """
            /OC /Hidden BDC
            1 0 0 rg
            20 80 60 40 re
            f
            BT /F1 16 Tf 1 0 0 1 20 150 Tm (Hidden) Tj ET
            q
            20 0 0 20 150 80 cm
            /Im1 Do
            Q
            EMC
            0 0.6 0 rg
            90 80 40 40 re
            f
            BT /F1 16 Tf 1 0 0 1 20 40 Tm (Visible) Tj ET
            """.TrimEnd('\r', '\n');
        byte[] streamBytes = Encoding.ASCII.GetBytes(streamContent);
        byte[] imageStream = CompressWithDeflate(new byte[] { 0, 255, 0 });

        using var pdf = new MemoryStream();
        WriteAscii(pdf, "%PDF-1.4\n");
        WriteAscii(pdf, "1 0 obj\n<< /Type /Catalog /Pages 2 0 R /OCProperties << /OCGs [7 0 R] /D << /OFF [7 0 R] >> >> >>\nendobj\n");
        WriteAscii(pdf, "2 0 obj\n<< /Type /Pages /Count 1 /Kids [3 0 R] /MediaBox [0 0 240 200] >>\nendobj\n");
        WriteAscii(pdf, "3 0 obj\n<< /Type /Page /Parent 2 0 R /Resources << /Properties << /Hidden 7 0 R >> /Font << /F1 6 0 R >> /XObject << /Im1 5 0 R >> >> /Contents 4 0 R >>\nendobj\n");
        WriteAscii(pdf, "4 0 obj\n<< /Length " + streamBytes.Length.ToString(System.Globalization.CultureInfo.InvariantCulture) + " >>\nstream\n");
        pdf.Write(streamBytes, 0, streamBytes.Length);
        WriteAscii(pdf, "\nendstream\nendobj\n");
        WriteAscii(pdf, "5 0 obj\n<< /Type /XObject /Subtype /Image /Width 1 /Height 1 /ColorSpace /DeviceRGB /BitsPerComponent 8 /Filter /FlateDecode /Length " + imageStream.Length.ToString(System.Globalization.CultureInfo.InvariantCulture) + " >>\nstream\n");
        pdf.Write(imageStream, 0, imageStream.Length);
        WriteAscii(pdf, "\nendstream\nendobj\n");
        WriteAscii(pdf, "6 0 obj\n<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>\nendobj\n");
        WriteAscii(pdf, "7 0 obj\n<< /Type /OCG /Name (Hidden layer) >>\nendobj\n");
        WriteAscii(pdf, "trailer\n<< /Root 1 0 R >>\n%%EOF\n");
        return pdf.ToArray();
    }

    private static byte[] BuildHiddenOptionalContentType3Pdf(bool includeEncoding = true) {
        string streamContent = "/OC /Hidden BDC BT /FType3 18 Tf 20 100 Td (A) Tj ET EMC";
        byte[] streamBytes = Encoding.ASCII.GetBytes(streamContent);
        string encoding = includeEncoding ? " /Encoding << /Differences [65 /A] >>" : string.Empty;
        string type3Font = "5 0 obj\n<< /Type /Font /Subtype /Type3 /FontBBox [0 0 500 700] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs << /A 6 0 R >>" + encoding + " /FirstChar 65 /LastChar 65 /Widths [500] /Resources << >> >>\nendobj";
        string glyphA = BuildStreamObject(6, "<<", "500 0 d0 0 0 500 700 re f");

        using var pdf = new MemoryStream();
        WriteAscii(pdf, "%PDF-1.4\n");
        WriteAscii(pdf, "1 0 obj\n<< /Type /Catalog /Pages 2 0 R /OCProperties << /OCGs [7 0 R] /D << /OFF [7 0 R] >> >> >>\nendobj\n");
        WriteAscii(pdf, "2 0 obj\n<< /Type /Pages /Count 1 /Kids [3 0 R] /MediaBox [0 0 240 200] >>\nendobj\n");
        WriteAscii(pdf, "3 0 obj\n<< /Type /Page /Parent 2 0 R /Resources << /Properties << /Hidden 7 0 R >> /Font << /FType3 5 0 R >> >> /Contents 4 0 R >>\nendobj\n");
        WriteAscii(pdf, "4 0 obj\n<< /Length " + streamBytes.Length.ToString(System.Globalization.CultureInfo.InvariantCulture) + " >>\nstream\n");
        pdf.Write(streamBytes, 0, streamBytes.Length);
        WriteAscii(pdf, "\nendstream\nendobj\n");
        WriteAscii(pdf, type3Font + "\n" + glyphA + "\n");
        WriteAscii(pdf, "7 0 obj\n<< /Type /OCG /Name (Hidden layer) >>\nendobj\n");
        WriteAscii(pdf, "trailer\n<< /Root 1 0 R >>\n%%EOF\n");
        return pdf.ToArray();
    }

    private static byte[] BuildInlineDeviceRgbImagePdf() {
        using var content = new MemoryStream();
        WriteAscii(content, "q\n20 0 0 20 40 80 cm\nBI\n/W 1\n/H 1\n/CS /RGB\n/BPC 8\nID\n");
        content.WriteByte(0);
        content.WriteByte(255);
        content.WriteByte(0);
        WriteAscii(content, "\nEI\nQ");
        byte[] contentBytes = content.ToArray();

        using var pdf = new MemoryStream();
        WriteAscii(pdf, "%PDF-1.4\n");
        WriteAscii(pdf, "1 0 obj\n<< /Type /Catalog /Pages 2 0 R >>\nendobj\n");
        WriteAscii(pdf, "2 0 obj\n<< /Type /Pages /Count 1 /Kids [3 0 R] /MediaBox [0 0 240 200] >>\nendobj\n");
        WriteAscii(pdf, "3 0 obj\n<< /Type /Page /Parent 2 0 R /Resources << >> /Contents 4 0 R >>\nendobj\n");
        WriteAscii(pdf, "4 0 obj\n<< /Length " + contentBytes.Length.ToString(System.Globalization.CultureInfo.InvariantCulture) + " >>\nstream\n");
        pdf.Write(contentBytes, 0, contentBytes.Length);
        WriteAscii(pdf, "\nendstream\nendobj\n");
        WriteAscii(pdf, "trailer\n<< /Root 1 0 R >>\n%%EOF\n");
        return pdf.ToArray();
    }

    private static byte[] BuildInlineNamedDeviceRgbImagePdf() {
        byte[] encoded = Encoding.ASCII.GetBytes(EncodeAscii85(CompressWithDeflate(new byte[] { 0, 255, 0 })));
        using var content = new MemoryStream();
        WriteAscii(content, "q\n20 0 0 20 40 80 cm\nBI\n/W 1\n/H 1\n/CS /CsRgb\n/BPC 8\n/F [/A85 /Fl]\nID\n");
        content.Write(encoded, 0, encoded.Length);
        WriteAscii(content, "\nEI\nQ");
        byte[] contentBytes = content.ToArray();

        using var pdf = new MemoryStream();
        WriteAscii(pdf, "%PDF-1.4\n");
        WriteAscii(pdf, "1 0 obj\n<< /Type /Catalog /Pages 2 0 R >>\nendobj\n");
        WriteAscii(pdf, "2 0 obj\n<< /Type /Pages /Count 1 /Kids [3 0 R] /MediaBox [0 0 240 200] >>\nendobj\n");
        WriteAscii(pdf, "3 0 obj\n<< /Type /Page /Parent 2 0 R /Resources << /ColorSpace << /CsRgb /DeviceRGB >> >> /Contents 4 0 R >>\nendobj\n");
        WriteAscii(pdf, "4 0 obj\n<< /Length " + contentBytes.Length.ToString(System.Globalization.CultureInfo.InvariantCulture) + " >>\nstream\n");
        pdf.Write(contentBytes, 0, contentBytes.Length);
        WriteAscii(pdf, "\nendstream\nendobj\n");
        WriteAscii(pdf, "trailer\n<< /Root 1 0 R >>\n%%EOF\n");
        return pdf.ToArray();
    }

    private static byte[] BuildInlineDctImagePdf() {
        byte[] jpeg = OfficeJpegCodec.Encode(
            OfficeRasterImage.FromRgba32(1, 1, new byte[] { 255, 0, 0, 255 }),
            new OfficeJpegEncodeOptions {
                Quality = 100,
                Subsampling = OfficeJpegSubsampling.Y444
            });
        byte[] encodedJpeg = Encoding.ASCII.GetBytes(BitConverter.ToString(jpeg).Replace("-", string.Empty) + ">");
        using var content = new MemoryStream();
        WriteAscii(content, "q\n20 0 0 20 40 80 cm\nBI\n/W 1\n/H 1\n/CS /RGB\n/BPC 8\n/F [/AHx /DCT]\n/D [1 0 1 0 1 0]\nID\n");
        content.Write(encodedJpeg, 0, encodedJpeg.Length);
        WriteAscii(content, "\nEI\nQ");
        byte[] contentBytes = content.ToArray();

        using var pdf = new MemoryStream();
        WriteAscii(pdf, "%PDF-1.4\n");
        WriteAscii(pdf, "1 0 obj\n<< /Type /Catalog /Pages 2 0 R >>\nendobj\n");
        WriteAscii(pdf, "2 0 obj\n<< /Type /Pages /Count 1 /Kids [3 0 R] /MediaBox [0 0 240 200] >>\nendobj\n");
        WriteAscii(pdf, "3 0 obj\n<< /Type /Page /Parent 2 0 R /Resources << >> /Contents 4 0 R >>\nendobj\n");
        WriteAscii(pdf, "4 0 obj\n<< /Length " + contentBytes.Length.ToString(System.Globalization.CultureInfo.InvariantCulture) + " >>\nstream\n");
        pdf.Write(contentBytes, 0, contentBytes.Length);
        WriteAscii(pdf, "\nendstream\nendobj\n");
        WriteAscii(pdf, "trailer\n<< /Root 1 0 R >>\n%%EOF\n");
        return pdf.ToArray();
    }

    private static byte[] BuildInlineNamedDeviceRgbRawImagePdf() {
        using var content = new MemoryStream();
        WriteAscii(content, "q\n20 0 0 20 40 80 cm\nBI\n/W 5\n/H 1\n/CS /CsRgb\n/BPC 8\nID\n");
        byte[] samples = Encoding.ASCII.GetBytes("ABCDE/Unused cs");
        content.Write(samples, 0, samples.Length);
        WriteAscii(content, "\nEI\nQ\n0 0 1 rg\n120 80 20 20 re\nf");
        byte[] contentBytes = content.ToArray();

        using var pdf = new MemoryStream();
        WriteAscii(pdf, "%PDF-1.4\n");
        WriteAscii(pdf, "1 0 obj\n<< /Type /Catalog /Pages 2 0 R >>\nendobj\n");
        WriteAscii(pdf, "2 0 obj\n<< /Type /Pages /Count 1 /Kids [3 0 R] /MediaBox [0 0 240 200] >>\nendobj\n");
        WriteAscii(pdf, "3 0 obj\n<< /Type /Page /Parent 2 0 R /Resources << /ColorSpace << /CsRgb /DeviceRGB /Unused /DeviceCMYK >> >> /Contents 4 0 R >>\nendobj\n");
        WriteAscii(pdf, "4 0 obj\n<< /Length " + contentBytes.Length.ToString(System.Globalization.CultureInfo.InvariantCulture) + " >>\nstream\n");
        pdf.Write(contentBytes, 0, contentBytes.Length);
        WriteAscii(pdf, "\nendstream\nendobj\n");
        WriteAscii(pdf, "trailer\n<< /Root 1 0 R >>\n%%EOF\n");
        return pdf.ToArray();
    }

    private static byte[] BuildInlineDirectIccBasedRawImagePdf() {
        using var content = new MemoryStream();
        WriteAscii(content, "q\n20 0 0 20 40 80 cm\nBI\n/W 2\n/H 1\n/CS [/ICCBased 7 0 R]\n/BPC 8\nID\n");
        byte[] samples = { 32, 69, 73, 32, 0, 255 };
        content.Write(samples, 0, samples.Length);
        WriteAscii(content, "\nEI\nQ\n0 0 1 rg\n120 80 20 20 re\nf");
        byte[] contentBytes = content.ToArray();
        byte[] profile = PdfIccProfiles.SrgbIec6196621;

        using var pdf = new MemoryStream();
        WriteAscii(pdf, "%PDF-1.4\n");
        WriteAscii(pdf, "1 0 obj\n<< /Type /Catalog /Pages 2 0 R >>\nendobj\n");
        WriteAscii(pdf, "2 0 obj\n<< /Type /Pages /Count 1 /Kids [3 0 R] /MediaBox [0 0 240 200] >>\nendobj\n");
        WriteAscii(pdf, "3 0 obj\n<< /Type /Page /Parent 2 0 R /Resources << >> /Contents 4 0 R >>\nendobj\n");
        WriteAscii(pdf, "4 0 obj\n<< /Length " + contentBytes.Length.ToString(System.Globalization.CultureInfo.InvariantCulture) + " >>\nstream\n");
        pdf.Write(contentBytes, 0, contentBytes.Length);
        WriteAscii(pdf, "\nendstream\nendobj\n");
        WriteAscii(pdf, "7 0 obj\n<< /N 3 /Length " + profile.Length.ToString(System.Globalization.CultureInfo.InvariantCulture) + " >>\nstream\n");
        pdf.Write(profile, 0, profile.Length);
        WriteAscii(pdf, "\nendstream\nendobj\ntrailer\n<< /Root 1 0 R >>\n%%EOF\n");
        return pdf.ToArray();
    }

    private static byte[] CompressWithDeflate(byte[] input) {
        using var output = new MemoryStream();
        using (var deflate = new DeflateStream(output, CompressionLevel.Optimal, leaveOpen: true)) {
            deflate.Write(input, 0, input.Length);
        }

        return output.ToArray();
    }

    private static byte[] CreateMinimalJpeg(int width, int height) {
        return new byte[] {
            0xFF, 0xD8,
            0xFF, 0xC0,
            0x00, 0x11,
            0x08,
            (byte)(height >> 8), (byte)(height & 0xFF),
            (byte)(width >> 8), (byte)(width & 0xFF),
            0x03,
            0x01, 0x11, 0x00,
            0x02, 0x11, 0x00,
            0x03, 0x11, 0x00,
            0xFF, 0xD9
        };
    }

    private static string EncodeAscii85(byte[] input) {
        var builder = new StringBuilder();
        int index = 0;
        while (index + 4 <= input.Length) {
            uint value =
                ((uint)input[index] << 24) |
                ((uint)input[index + 1] << 16) |
                ((uint)input[index + 2] << 8) |
                input[index + 3];
            if (value == 0) {
                builder.Append('z');
            } else {
                AppendAscii85Tuple(builder, value, 5);
            }

            index += 4;
        }

        int remaining = input.Length - index;
        if (remaining > 0) {
            uint value = 0;
            for (int i = 0; i < remaining; i++) {
                value |= (uint)input[index + i] << (24 - i * 8);
            }

            AppendAscii85Tuple(builder, value, remaining + 1);
        }

        builder.Append("~>");
        return builder.ToString();
    }

    private static void AppendAscii85Tuple(StringBuilder builder, uint value, int count) {
        var tuple = new char[5];
        for (int i = 4; i >= 0; i--) {
            tuple[i] = (char)(value % 85 + 33);
            value /= 85;
        }

        for (int i = 0; i < count; i++) {
            builder.Append(tuple[i]);
        }
    }

    private static void WriteAscii(Stream stream, string value) {
        byte[] bytes = Encoding.ASCII.GetBytes(value);
        stream.Write(bytes, 0, bytes.Length);
    }

    private static string BuildStreamObject(int objectNumber, string dictionaryPrefix, string streamContent) {
        streamContent = streamContent.TrimEnd('\r', '\n');
        int streamLength = Encoding.ASCII.GetByteCount(streamContent);
        return string.Join("\n", new[] {
            objectNumber.ToString(System.Globalization.CultureInfo.InvariantCulture) + " 0 obj",
            dictionaryPrefix + " /Length " + streamLength.ToString(System.Globalization.CultureInfo.InvariantCulture) + " >>",
            "stream",
            streamContent,
            "endstream",
            "endobj"
        });
    }

    private sealed class WriteOnlyStream : Stream {
        public override bool CanRead => false;

        public override bool CanSeek => false;

        public override bool CanWrite => true;

        public override long Length => 0;

        public override long Position {
            get => 0;
            set => throw new NotSupportedException();
        }

        public override void Flush() {
        }

        public override int Read(byte[] buffer, int offset, int count) {
            throw new NotSupportedException();
        }

        public override long Seek(long offset, SeekOrigin origin) {
            throw new NotSupportedException();
        }

        public override void SetLength(long value) {
            throw new NotSupportedException();
        }

        public override void Write(byte[] buffer, int offset, int count) {
        }
    }

    private sealed class TestRasterImageCodec : IOfficeRasterImageCodec {
        public bool WasCalled { get; private set; }
        public bool TryDecode(byte[] encodedBytes, string? contentType, out OfficeRasterImage? image) {
            WasCalled = true;
            Assert.Equal("image/jpeg", contentType);
            image = new OfficeRasterImage(1, 1, OfficeColor.FromRgb(255, 0, 0));
            return true;
        }
    }
}
