using OfficeIMO.Pdf;
using System.Globalization;
using System.Text;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public class PdfPageInteractionMapTests {
    [Theory]
    [InlineData("first ", "second")]
    [InlineData("first", " second")]
    public void SelectionPreservesLineBoundariesBesideAuthoredSpaces(string first, string second) {
        byte[] source = BuildSinglePagePdf("BT /F1 12 Tf 20 150 Td (" + first + ") Tj 0 -30 Td (" + second + ") Tj ET");
        var map = PdfPageInteractionMap.Create(source, 1);
        string copied = map.GetSelectedText(0, 0, map.Width, map.Height);
        Assert.Contains(Environment.NewLine, copied);
        Assert.Equal("first", copied.Split(new[] { Environment.NewLine }, StringSplitOptions.None)[0].Trim());
        Assert.Equal("second", copied.Split(new[] { Environment.NewLine }, StringSplitOptions.None)[1].Trim());
    }

    [Fact]
    public void InteractionKind_PreservesPublishedNumericValues() {
        Assert.Equal(0, (int) PdfInteractionKind.Text);
        Assert.Equal(1, (int) PdfInteractionKind.Link);
        Assert.Equal(2, (int) PdfInteractionKind.Annotation);
        Assert.Equal(3, (int) PdfInteractionKind.FormWidget);
        Assert.Equal(4, (int) PdfInteractionKind.Image);
    }

    [Fact]
    public void InteractionMap_ProjectsTextLinksAnnotationsAndWidgets() {
        byte[] source = PdfDocument.Create()
            .Paragraph(paragraph => { paragraph.AddText("Selectable text "); paragraph.AddHyperlink("project", "https://officeimo.net/"); })
            .TextField("Person.Name", value: "Ada")
            .ToBytes();
        source = PdfAnnotationEditor.AddStampAnnotation(
            source,
            new PdfStampAnnotationOptions {
                X = 72,
                Y = 500,
                Width = 120,
                Height = 40,
                Contents = "Review stamp"
            }).Bytes;

        PdfPageInteractionMap map = PdfDocument.Load(source).Render.Interactions(1);

        Assert.Contains(map.Regions, region => region.Kind == PdfInteractionKind.Text && region.Text == "S");
        PdfPageInteractionRegion link = Assert.Single(map.Regions, region => region.Kind == PdfInteractionKind.Link);
        PdfPageInteractionRegion annotation = Assert.Single(map.Regions, region => region.Kind == PdfInteractionKind.Annotation && region.Subtype == "Stamp");
        PdfPageInteractionRegion widget = Assert.Single(map.Regions, region => region.Kind == PdfInteractionKind.FormWidget);
        Assert.Equal("https://officeimo.net/", link.Target);
        Assert.Equal("Review stamp", annotation.Text);
        Assert.Equal("Person.Name", widget.FieldName);
        Assert.Contains(link, map.HitTest((link.Quad.Left + link.Quad.Right) / 2D, (link.Quad.Top + link.Quad.Bottom) / 2D));
        Assert.Contains(annotation, map.HitTest((annotation.Quad.Left + annotation.Quad.Right) / 2D, (annotation.Quad.Top + annotation.Quad.Bottom) / 2D));
        Assert.Contains(widget, map.HitTest((widget.Quad.Left + widget.Quad.Right) / 2D, (widget.Quad.Top + widget.Quad.Bottom) / 2D));
        Assert.Contains("Selectable text", map.GetSelectedText(0, 0, map.Width, map.Height), StringComparison.Ordinal);
    }

    [Fact]
    public void InteractionMap_AppliesCropAndPageRotationToVisualCoordinates() {
        byte[] source = PdfDocument.Create()
            .Paragraph(paragraph => paragraph.AddHyperlink("rotated link", "https://example.com/rotated"))
            .ToBytes();
        source = PdfPageEditor.SetCropBox(source, 0, 200, 595, 842);
        source = PdfPageEditor.RotatePages(source, 90);

        PdfPageInteractionMap map = PdfPageInteractionMap.Create(source, 1);
        PdfPageInteractionRegion link = Assert.Single(map.Regions, region => region.Kind == PdfInteractionKind.Link);

        Assert.True(PdfReadDocument.Open(source).Pages[0].GetGeometry().IsCropBoxClamped);
        Assert.Equal(592, map.Width);
        Assert.Equal(595, map.Height);
        Assert.InRange(link.Quad.Left, 0, map.Width);
        Assert.InRange(link.Quad.Right, 0, map.Width);
        Assert.InRange(link.Quad.Top, 0, map.Height);
        Assert.InRange(link.Quad.Bottom, 0, map.Height);
        Assert.Contains(link, map.HitTest((link.Quad.Left + link.Quad.Right) / 2D, (link.Quad.Top + link.Quad.Bottom) / 2D));
    }

    [Fact]
    public void InteractionMap_ProjectsExactEditableImagePlacement() {
        byte[] source = PdfDocument.Create()
            .Paragraph(paragraph => paragraph.AddText("Image interaction"))
            .ToBytes();
        PdfDocument withImage = PdfDocument.Load(source).Images.Add(
            new PdfPageRegion(1, 50D, 60D, 40D, 20D),
            PdfPngTestImages.CreateRgbPng(255, 0, 0)).Document;

        PdfPageInteractionMap map = withImage.Reader.Interactions(1);
        PdfPageInteractionRegion image = Assert.Single(map.Regions, region => region.Kind == PdfInteractionKind.Image);

        Assert.NotNull(image.ImagePlacement);
        Assert.Equal(50D, image.ImagePlacement!.X, 3);
        Assert.Equal(60D, image.ImagePlacement.Y, 3);
        Assert.Equal(40D, image.ImagePlacement.Width, 3);
        Assert.Equal(20D, image.ImagePlacement.Height, 3);
        Assert.Contains(image, map.HitTest(
            (image.Quad.Left + image.Quad.Right) / 2D,
            (image.Quad.Top + image.Quad.Bottom) / 2D));

        PdfImageEditResult removed = withImage.Images.Remove(image.ImagePlacement);
        Assert.Empty(removed.Document.Images.GetPlacements());
    }

    [Fact]
    public void InteractionMap_ScalesImageGeometryByUserUnit() {
        const string content = "q 100 0 0 100 0 0 cm /Im1 Do Q";
        byte[] source = Encoding.ASCII.GetBytes(string.Join("\n", new[] {
            "%PDF-1.7",
            "1 0 obj", "<< /Type /Catalog /Pages 2 0 R >>", "endobj",
            "2 0 obj", "<< /Type /Pages /Count 1 /Kids [3 0 R] >>", "endobj",
            "3 0 obj", "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 200 200] /UserUnit 2 /Resources << /XObject << /Im1 5 0 R >> >> /Contents 4 0 R >>", "endobj",
            "4 0 obj", "<< /Length " + content.Length.ToString(CultureInfo.InvariantCulture) + " >>", "stream", content, "endstream", "endobj",
            "5 0 obj", "<< /Type /XObject /Subtype /Image /Width 1 /Height 1 /ColorSpace /DeviceRGB /BitsPerComponent 8 /Length 3 >>", "stream", "RGB", "endstream", "endobj",
            "trailer", "<< /Root 1 0 R /Size 6 >>", "%%EOF"
        }));

        PdfPageInteractionMap map = PdfPageInteractionMap.Create(source, 1);
        PdfPageInteractionRegion image = Assert.Single(map.Regions, static region => region.Kind == PdfInteractionKind.Image);

        Assert.Equal(400D, map.Width, 3);
        Assert.Equal(400D, map.Height, 3);
        Assert.Equal(0D, image.Quad.Left, 3);
        Assert.Equal(200D, image.Quad.Right, 3);
        Assert.Equal(200D, image.Quad.Top, 3);
        Assert.Equal(400D, image.Quad.Bottom, 3);
        Assert.Contains(image, map.HitTest(100D, 300D));
    }

    [Fact]
    public void InteractionMap_ScalesTextHeightByUserUnit() {
        const string content = "BT /F1 10 Tf 20 50 Td (A) Tj ET";
        byte[] source = Encoding.ASCII.GetBytes(string.Join("\n", new[] {
            "%PDF-1.7",
            "1 0 obj", "<< /Type /Catalog /Pages 2 0 R >>", "endobj",
            "2 0 obj", "<< /Type /Pages /Count 1 /Kids [3 0 R] >>", "endobj",
            "3 0 obj", "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 200 200] /UserUnit 2 /Resources << /Font << /F1 5 0 R >> >> /Contents 4 0 R >>", "endobj",
            "4 0 obj", "<< /Length " + content.Length.ToString(CultureInfo.InvariantCulture) + " >>", "stream", content, "endstream", "endobj",
            "5 0 obj", "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>", "endobj",
            "trailer", "<< /Root 1 0 R /Size 6 >>", "%%EOF"
        }));

        PdfPageInteractionMap map = PdfPageInteractionMap.Create(source, 1);
        PdfPageInteractionRegion text = Assert.Single(map.TextRegions);

        Assert.Equal(24D, text.Quad.Height, 3);
        Assert.Contains(text, map.HitTest((text.Quad.Left + text.Quad.Right) / 2D, text.Quad.Top + 5D));
    }

    [Fact]
    public void InteractionMap_ProjectsImageThroughCropAndPageRotation() {
        byte[] source = PdfDocument.Create()
            .Paragraph(paragraph => paragraph.AddText("Rotated image interaction"))
            .ToBytes();
        byte[] withImage = PdfDocument.Load(source).Images.Add(
            new PdfPageRegion(1, 75D, 90D, 45D, 30D),
            PdfPngTestImages.CreateRgbPng(0, 128, 255)).Document.ToBytes();
        withImage = PdfPageEditor.SetCropBox(withImage, 20D, 40D, 400D, 600D);
        withImage = PdfPageEditor.RotatePages(withImage, 90);

        PdfPageInteractionMap map = PdfPageInteractionMap.Create(withImage, 1);
        PdfPageInteractionRegion image = Assert.Single(map.Regions, region => region.Kind == PdfInteractionKind.Image);

        Assert.InRange(image.Quad.Left, 0D, map.Width);
        Assert.InRange(image.Quad.Right, 0D, map.Width);
        Assert.InRange(image.Quad.Top, 0D, map.Height);
        Assert.InRange(image.Quad.Bottom, 0D, map.Height);
        Assert.Contains(image, map.HitTest(
            (image.Quad.Left + image.Quad.Right) / 2D,
            (image.Quad.Top + image.Quad.Bottom) / 2D));
    }

    [Fact]
    public void InteractionMap_ClipsImageHitRegionToExactVisibleRectangle() {
        const string content = "q 50 50 50 50 re W n 100 0 0 100 0 0 cm /Im1 Do Q";
        byte[] source = Encoding.ASCII.GetBytes(string.Join("\n", new[] {
            "%PDF-1.7",
            "1 0 obj", "<< /Type /Catalog /Pages 2 0 R >>", "endobj",
            "2 0 obj", "<< /Type /Pages /Count 1 /Kids [3 0 R] >>", "endobj",
            "3 0 obj", "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 200 200] /Resources << /XObject << /Im1 5 0 R >> >> /Contents 4 0 R >>", "endobj",
            "4 0 obj", "<< /Length " + content.Length.ToString(CultureInfo.InvariantCulture) + " >>", "stream", content, "endstream", "endobj",
            "5 0 obj", "<< /Type /XObject /Subtype /Image /Width 1 /Height 1 /ColorSpace /DeviceRGB /BitsPerComponent 8 /Length 3 >>", "stream", "RGB", "endstream", "endobj",
            "trailer", "<< /Root 1 0 R /Size 6 >>", "%%EOF"
        }));

        PdfImagePlacement placement = Assert.Single(PdfDocument.Load(source).Images.GetPlacements());
        Assert.NotNull(placement.Clip);
        Assert.True(placement.Clip!.IsRectangle);
        Assert.True(placement.Clip.IsExact);
        PdfPageInteractionMap map = PdfPageInteractionMap.Create(source, 1);
        PdfPageInteractionRegion image = Assert.Single(map.Regions, static region => region.Kind == PdfInteractionKind.Image);

        Assert.Equal(50D, image.Quad.Left, 3);
        Assert.Equal(100D, image.Quad.Right, 3);
        Assert.Equal(100D, image.Quad.Top, 3);
        Assert.Equal(150D, image.Quad.Bottom, 3);
        Assert.DoesNotContain(image, map.HitTest(25D, 125D));
        Assert.Contains(image, map.HitTest(75D, 125D));
    }

    [Fact]
    public void InteractionMap_RetainsImageIdentityUnderNonrectangularClipping() {
        const string content = "q 20 20 m 80 20 l 50 80 l h W n 100 0 0 100 0 0 cm /Im1 Do Q";
        byte[] source = Encoding.ASCII.GetBytes(string.Join("\n", new[] {
            "%PDF-1.7",
            "1 0 obj", "<< /Type /Catalog /Pages 2 0 R >>", "endobj",
            "2 0 obj", "<< /Type /Pages /Count 1 /Kids [3 0 R] >>", "endobj",
            "3 0 obj", "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 200 200] /Resources << /XObject << /Im1 5 0 R >> >> /Contents 4 0 R >>", "endobj",
            "4 0 obj", "<< /Length " + content.Length.ToString(CultureInfo.InvariantCulture) + " >>", "stream", content, "endstream", "endobj",
            "5 0 obj", "<< /Type /XObject /Subtype /Image /Width 1 /Height 1 /ColorSpace /DeviceRGB /BitsPerComponent 8 /Length 3 >>", "stream", "RGB", "endstream", "endobj",
            "trailer", "<< /Root 1 0 R /Size 6 >>", "%%EOF"
        }));

        PdfImagePlacement placement = Assert.Single(PdfDocument.Load(source).Images.GetPlacements());
        Assert.NotNull(placement.Clip);
        Assert.False(placement.Clip!.IsRectangle);
        Assert.True(placement.Clip.IsExact);

        PdfPageInteractionMap map = PdfPageInteractionMap.Create(source, 1);
        PdfPageInteractionRegion image = Assert.Single(map.Regions, static region => region.Kind == PdfInteractionKind.Image);

        Assert.NotNull(image.ImagePlacement);
        Assert.NotNull(image.ImagePlacement!.Clip);
        Assert.False(image.ImagePlacement.Clip!.IsRectangle);
        Assert.Equal(20D, image.Quad.Left, 3);
        Assert.Equal(80D, image.Quad.Right, 3);
        Assert.Equal(120D, image.Quad.Top, 3);
        Assert.Equal(180D, image.Quad.Bottom, 3);
        Assert.Contains(image, map.HitTest(50D, 150D));
    }

    [Theory]
    [InlineData(0, 30D, 60D, 80D, 110D)]
    [InlineData(90, 10D, 30D, 60D, 80D)]
    [InlineData(270, 60D, 80D, 110D, 130D)]
    public void InteractionMap_ClipsImageUsingSourceCoordinatesOnOffsetRotatedCrop(
        int rotation,
        double expectedLeft,
        double expectedTop,
        double expectedRight,
        double expectedBottom) {
        const string content = "q 50 50 50 50 re W n 100 0 0 100 0 0 cm /Im1 Do Q";
        byte[] source = Encoding.ASCII.GetBytes(string.Join("\n", new[] {
            "%PDF-1.7",
            "1 0 obj", "<< /Type /Catalog /Pages 2 0 R >>", "endobj",
            "2 0 obj", "<< /Type /Pages /Count 1 /Kids [3 0 R] >>", "endobj",
            "3 0 obj", "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 200 200] /CropBox [20 40 180 160] /Rotate " + rotation.ToString(CultureInfo.InvariantCulture) + " /Resources << /XObject << /Im1 5 0 R >> >> /Contents 4 0 R >>", "endobj",
            "4 0 obj", "<< /Length " + content.Length.ToString(CultureInfo.InvariantCulture) + " >>", "stream", content, "endstream", "endobj",
            "5 0 obj", "<< /Type /XObject /Subtype /Image /Width 1 /Height 1 /ColorSpace /DeviceRGB /BitsPerComponent 8 /Length 3 >>", "stream", "RGB", "endstream", "endobj",
            "trailer", "<< /Root 1 0 R /Size 6 >>", "%%EOF"
        }));

        PdfPageInteractionMap map = PdfPageInteractionMap.Create(source, 1);
        PdfPageInteractionRegion image = Assert.Single(map.Regions, static region => region.Kind == PdfInteractionKind.Image);

        Assert.Equal(expectedLeft, image.Quad.Left, 3);
        Assert.Equal(expectedTop, image.Quad.Top, 3);
        Assert.Equal(expectedRight, image.Quad.Right, 3);
        Assert.Equal(expectedBottom, image.Quad.Bottom, 3);
        Assert.DoesNotContain(image, map.HitTest(Math.Max(0D, expectedLeft - 10D), (expectedTop + expectedBottom) / 2D));
        Assert.Contains(image, map.HitTest((expectedLeft + expectedRight) / 2D, (expectedTop + expectedBottom) / 2D));
    }

    [Fact]
    public void InteractionMap_EnforcesTextRegionBudget() {
        byte[] source = PdfDocument.Create()
            .Paragraph(paragraph => paragraph.AddText("More than one glyph"))
            .ToBytes();

        OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() =>
            PdfPageInteractionMap.Create(source, 1, new PdfPageInteractionOptions { MaxTextRegions = 1 }));

        Assert.Equal(nameof(PdfPageInteractionOptions.MaxTextRegions), exception.LimitName);
        Assert.Equal(1, exception.Limit);
    }

    [Fact]
    public void InteractionMap_EnforcesImageRegionBudget() {
        byte[] source = PdfDocument.Create()
            .Paragraph(paragraph => paragraph.AddText("Image budget"))
            .ToBytes();
        PdfDocument first = PdfDocument.Load(source).Images.Add(
            new PdfPageRegion(1, 20D, 20D, 20D, 20D),
            PdfPngTestImages.CreateRgbPng(255, 0, 0)).Document;
        byte[] second = first.Images.Add(
            new PdfPageRegion(1, 60D, 20D, 20D, 20D),
            PdfPngTestImages.CreateRgbPng(0, 0, 255)).Document.ToBytes();

        OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() =>
            PdfPageInteractionMap.Create(second, 1, new PdfPageInteractionOptions { MaxImageRegions = 1 }));

        Assert.Equal(nameof(PdfPageInteractionOptions.MaxImageRegions), exception.LimitName);
        Assert.Equal(1, exception.Limit);
    }

    [Fact]
    public void InteractionMap_CountsOnlyTextRegionsThatIntersectThePage() {
        const string content = "BT /F1 12 Tf 10000 10000 Td (off-page text) Tj ET";
        byte[] source = Encoding.ASCII.GetBytes(string.Join("\n", new[] {
            "%PDF-1.7",
            "1 0 obj", "<< /Type /Catalog /Pages 2 0 R >>", "endobj",
            "2 0 obj", "<< /Type /Pages /Count 1 /Kids [3 0 R] >>", "endobj",
            "3 0 obj", "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 200 200] /Resources << /Font << /F1 5 0 R >> >> /Contents 4 0 R >>", "endobj",
            "4 0 obj", "<< /Length " + content.Length.ToString(CultureInfo.InvariantCulture) + " >>", "stream", content, "endstream", "endobj",
            "5 0 obj", "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>", "endobj",
            "trailer", "<< /Root 1 0 R /Size 6 >>", "%%EOF"
        }));

        PdfPageInteractionMap map = PdfPageInteractionMap.Create(
            source,
            1,
            new PdfPageInteractionOptions { MaxTextRegions = 1 });

        Assert.Empty(map.TextRegions);
    }

    [Fact]
    public void InteractionMap_CountsOnlyImageRegionsThatIntersectThePage() {
        byte[] source = PdfDocument.Create(compose => compose.Page(page => page.Size(global::OfficeIMO.OfficeLength.Points(200D), global::OfficeIMO.OfficeLength.Points(200D)))).ToBytes();
        PdfDocument offPage = PdfDocument.Load(source).Images.Add(
            new PdfPageRegion(1, 10000D, 10000D, 20D, 20D),
            PdfPngTestImages.CreateRgbPng(255, 0, 0)).Document;
        byte[] withVisibleImage = offPage.Images.Add(
            new PdfPageRegion(1, 20D, 20D, 20D, 20D),
            PdfPngTestImages.CreateRgbPng(0, 0, 255)).Document.ToBytes();

        PdfPageInteractionMap map = PdfPageInteractionMap.Create(
            withVisibleImage,
            1,
            new PdfPageInteractionOptions { MaxImageRegions = 1 });

        PdfPageInteractionRegion image = Assert.Single(map.Regions, region => region.Kind == PdfInteractionKind.Image);
        Assert.Equal(20D, image.ImagePlacement!.X, 3);
        Assert.Equal(20D, image.ImagePlacement.Y, 3);
    }

    [Fact]
    public void InteractionMap_BoundsOffPageImagePlacementDiscovery() {
        string content = string.Concat(Enumerable.Repeat("q 10 0 0 10 10000 10000 cm /Im Do Q\n", 33));
        byte[] source = Encoding.ASCII.GetBytes(string.Join("\n", new[] {
            "%PDF-1.7",
            "1 0 obj", "<< /Type /Catalog /Pages 2 0 R >>", "endobj",
            "2 0 obj", "<< /Type /Pages /Count 1 /Kids [3 0 R] >>", "endobj",
            "3 0 obj", "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 200 200] /Resources << /XObject << /Im 5 0 R >> >> /Contents 4 0 R >>", "endobj",
            "4 0 obj", "<< /Length " + content.Length.ToString(CultureInfo.InvariantCulture) + " >>", "stream", content, "endstream", "endobj",
            "5 0 obj", "<< /Type /XObject /Subtype /Image /Width 1 /Height 1 /ColorSpace /DeviceRGB /BitsPerComponent 8 /Length 3 >>", "stream", "abc", "endstream", "endobj",
            "trailer", "<< /Root 1 0 R /Size 6 >>", "%%EOF"
        }));

        OfficeLimitExceededException error = Assert.Throws<OfficeLimitExceededException>(() =>
            PdfPageInteractionMap.Create(source, 1, new PdfPageInteractionOptions { MaxImageRegions = 1 }));
        Assert.Equal(nameof(PdfPageInteractionOptions.MaxImageRegions), error.LimitName);
        Assert.Equal(32, error.Limit);
    }

    [Fact]
    public void InteractionMap_IncludesVisibleArtifactTextAndUsesItsActualTextReplacement() {
        const string content =
            "/Artifact BMC\n" +
            "/Span << /ActualText (Logical footer) >> BDC\n" +
            "BT /F1 12 Tf 20 50 Td (painted) Tj ET\n" +
            "EMC\n" +
            "EMC";
        byte[] source = BuildSinglePagePdf(content);

        PdfPageInteractionMap map = PdfPageInteractionMap.Create(source, 1);

        Assert.Contains("Logical footer", string.Concat(map.TextRegions.Select(static region => region.Text)), StringComparison.Ordinal);
        Assert.DoesNotContain("painted", string.Concat(map.TextRegions.Select(static region => region.Text)), StringComparison.Ordinal);
    }

    [Fact]
    public void InteractionMap_UsesExtractedAdvanceForNarrowGlyphHitRegions() {
        byte[] source = BuildSinglePagePdf("BT /F1 12 Tf 20 50 Td (iiii) Tj ET");

        PdfPageInteractionMap map = PdfPageInteractionMap.Create(source, 1);

        Assert.Equal(4, map.TextRegions.Count);
        Assert.Contains(map.TextRegions[0], map.HitTest(21D, 145D));
        Assert.DoesNotContain(map.HitTest(40D, 145D), static region => region.Kind == PdfInteractionKind.Text);
    }

    [Fact]
    public void InteractionMap_ProjectsMirroredCharacterAdvancesAlongTheResolvedTextDirection() {
        byte[] source = BuildSinglePagePdf("BT /F1 12 Tf 100 50 Td -100 Tz (AB) Tj ET");

        PdfPageInteractionMap map = PdfPageInteractionMap.Create(source, 1);

        Assert.Equal(2, map.TextRegions.Count);
        Assert.All(map.TextRegions, region => Assert.True(region.Quad.Right <= 100.001D, $"Unexpected mirrored text quad {region.Quad.Left:R}..{region.Quad.Right:R}."));
        PdfSelectionQuad first = map.TextRegions[0].Quad;
        double centerY = (first.Top + first.Bottom) / 2D;
        Assert.Contains(map.TextRegions[0], map.HitTest((first.Left + first.Right) / 2D, centerY));
        Assert.DoesNotContain(map.HitTest(104D, centerY), static region => region.Kind == PdfInteractionKind.Text);
    }

    [Fact]
    public void ResolvedCharacterAdvanceBoundariesNormalizeMirroredTextSpaceAdvances() {
        var span = new PdfTextSpan(
            "AB", "F1", 12D, 100D, 50D, 10D, color: null, isVisible: true,
            rotationDegrees: 180D, baseFont: "Helvetica", clipPath: null,
            characterAdvances: new[] { -4D, -6D });

        bool projected = PdfTextAdvanceProjection.TryGetResolvedBoundaries(span, out double[] boundaries);

        Assert.True(projected);
        Assert.Equal(new[] { 0D, 4D, 10D }, boundaries);
    }

    private static byte[] BuildSinglePagePdf(string content) => Encoding.ASCII.GetBytes(string.Join("\n", new[] {
        "%PDF-1.7",
        "1 0 obj", "<< /Type /Catalog /Pages 2 0 R >>", "endobj",
        "2 0 obj", "<< /Type /Pages /Count 1 /Kids [3 0 R] >>", "endobj",
        "3 0 obj", "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 200 200] /Resources << /Font << /F1 5 0 R >> >> /Contents 4 0 R >>", "endobj",
        "4 0 obj", "<< /Length " + content.Length.ToString(CultureInfo.InvariantCulture) + " >>", "stream", content, "endstream", "endobj",
        "5 0 obj", "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>", "endobj",
        "trailer", "<< /Root 1 0 R /Size 6 >>", "%%EOF"
    }));
}
