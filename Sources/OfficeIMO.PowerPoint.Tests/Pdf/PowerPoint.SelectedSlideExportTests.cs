using OfficeIMO.Drawing;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public sealed class PowerPointSelectedSlideExportTests {
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ExhaustedImageBudgetRetainsFollowingSolidAndGradientBackgrounds(bool gradient) {
        using var deck = PowerPointDocument.Create();
        deck.SlideSize.Size(OfficeIMO.OfficeLength.Points(100),OfficeIMO.OfficeLength.Points(60));
        byte[] picture = OfficePngWriter.Encode(new OfficeRasterImage(2, 2, OfficeColor.CornflowerBlue));
        deck.AddSlide().AddImage(new MemoryStream(picture), OfficeImageFormat.Png,
            global::OfficeIMO.OfficeLength.Emus(PowerPointUnits.FromPoints(10)), global::OfficeIMO.OfficeLength.Emus(PowerPointUnits.FromPoints(10)),
            global::OfficeIMO.OfficeLength.Emus(PowerPointUnits.FromPoints(20)), global::OfficeIMO.OfficeLength.Emus(PowerPointUnits.FromPoints(20)));
        var background = deck.AddSlide();
        if (gradient) background.BackgroundGradient(OfficeColor.Parse("123456"), OfficeColor.Parse("123456"), 0);
        else background.BackgroundColor = OfficeColor.Parse("123456");
        deck.AddSlide().BackgroundImage(new MemoryStream(picture), OfficeImageFormat.Png);

        var images = deck.ToImages(new PowerPointImageExportOptions {
            MaxTotalEmbeddedImageBytes = picture.Length
        });

        Assert.Equal(3, images.Count);
        Assert.True(OfficePngReader.TryDecode(images[1].Bytes, out OfficeRasterImage? image));
        Assert.Equal(OfficeColor.FromRgb(18, 52, 86), image!.GetPixel(5, 5));
        Assert.Single(images[1].Diagnostics, diagnostic => diagnostic.Code == "embedded-image-limit");
    }

    [Fact]
    public void OversizedSavedBackgroundImageReportsThePdfLimitAndStillExports() {
        using var source = PowerPointDocument.Create();
        byte[] picture = OfficePngWriter.Encode(new OfficeRasterImage(2, 2, OfficeColor.CornflowerBlue));
        source.AddSlide(PowerPointSlideLayoutType.Blank).BackgroundImage(new MemoryStream(picture), OfficeImageFormat.Png);

        using var reopened = PowerPointDocument.Load(new MemoryStream(source.ToBytes()));
        var result = reopened.ConvertToPdfWithEvidence(new PowerPointPdfExportOptions { MaxEmbeddedImageBytes = picture.Length - 1 });

        Assert.Single(result.Report.Diagnostics, diagnostic => diagnostic.Code == OfficeDiagnosticCodes.EmbeddedImageLimit);
        Assert.NotEmpty(result.ToBytes());
    }

    [Fact]
    public void MissingSlideBackgroundUsesTheSharedImageExportBackground() {
        using var deck = PowerPointDocument.Create();
        deck.SlideSize.Size(OfficeIMO.OfficeLength.Points(100),OfficeIMO.OfficeLength.Points(60));
        var slide = deck.AddSlide();
        byte[] bytes = slide.ToImage(new PowerPointImageExportOptions {
            Content = PowerPointSlideImageContent.None, BackgroundColor = OfficeColor.AliceBlue
        }).Bytes;
        Assert.True(OfficePngReader.TryDecode(bytes, out OfficeRasterImage? image));
        Assert.Equal(OfficeColor.AliceBlue, image!.GetPixel(5, 5));
    }

    [Fact]
    public void PartlyOffSlideFixedFrameKeepsOverflowVisibleBelowItsOriginalHeight() {
        using var deck = PowerPointDocument.Create();
        deck.SlideSize.Size(OfficeIMO.OfficeLength.Points(220),OfficeIMO.OfficeLength.Points(180));
        var slide = deck.AddSlide();
        var box = slide.AddTextBox("FIRST\nSECOND\nTAIL",global::OfficeIMO.OfficeLength.Points(-5),global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(100),global::OfficeIMO.OfficeLength.Points(12));
        box.FontFamily = "Helvetica";
        box.FontSize = global::OfficeIMO.OfficeLength.Points(12);
        box.TextAutoFit = PowerPointTextAutoFit.None;
        box.TextMarginLeft = global::OfficeIMO.OfficeLength.Points(15);
        box.TextMarginRight = box.TextMarginTop = box.TextMarginBottom = global::OfficeIMO.OfficeLength.Points(0);
        Assert.True(OfficePngReader.TryDecode(slide.ToImage().Bytes, out OfficeRasterImage? image));
        int paintedBelowFrame = 0;
        for (int y = 45; y < 80; y++)
            for (int x = 0; x < 100; x++) {
                var color = image!.GetPixel(x, y);
                if (color.R < 100 && color.G < 100 && color.B < 100) paintedBelowFrame++;
            }
        Assert.True(paintedBelowFrame > 0, "The final line must paint below the fixed text frame while remaining inside the slide.");
    }

    [Fact]
    public void SelectingOneSlideDoesNotReportLossFromUnselectedSlides() {
        using var deck = PowerPointDocument.Create();
        var good = deck.AddSlide();
        good.AddTextBox("SELECTED",global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(200),global::OfficeIMO.OfficeLength.Points(50));
        var omitted = deck.AddSlide();
        var first = omitted.AddRectangle(OfficeIMO.OfficeLength.Points(10), OfficeIMO.OfficeLength.Points(10), OfficeIMO.OfficeLength.Points(20), OfficeIMO.OfficeLength.Points(20));
        var second = omitted.AddRectangle(OfficeIMO.OfficeLength.Points(40), OfficeIMO.OfficeLength.Points(10), OfficeIMO.OfficeLength.Points(20), OfficeIMO.OfficeLength.Points(20));
        omitted.GroupShapes(new PowerPointShape[] { first, second }, "Not selected");
        var result = good.ToImage(new PowerPointImageExportOptions {
            Format = OfficeImageExportFormat.Svg,
            MaxGroupShapeDepth = 0
        });
        Assert.NotEmpty(result.Bytes);
        Assert.DoesNotContain(result.Diagnostics, diagnostic => diagnostic.Code == "group-depth-limit");
        Assert.DoesNotContain(result.Diagnostics, diagnostic => diagnostic.LossKind == OfficeConversionLossKind.Omission);
        Assert.Contains("SELECTED", string.Concat(good.CreateVisualSnapshot().TextSpans.Select(span => span.Text)));
    }
}
