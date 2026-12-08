using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public partial class PdfDocumentVisualQualityTests {
    [Fact]
    public void TextWatermark_RendersBehindContentWithOpacityAndRotation() {
        byte[] bytes = PdfDocument.Create()
            .Watermark(PdfTestWatermarks.Text("DRAFT", fontSize: 48, color: global::OfficeIMO.OfficeColor.FromRgb(120, 130, 150), opacity: 0.18, rotationDegrees: 45))
            .H1("Watermark proof")
            .Paragraph(p => p.AddText("Body content stays readable above the watermark."))
            .ToBytes();

        string raw = PdfTestContentText.ReadDecoded(bytes);
        string text = PdfReadDocument.Open(bytes).ExtractText();

        Assert.Contains("Watermark proof", text);
        Assert.Contains("DRAFT", text);
        Assert.Contains("/ExtGState", raw);
        Assert.Contains("/ca 0.18", raw, StringComparison.Ordinal);
        Assert.Contains("0.707 -0.707 0.707 0.707", raw, StringComparison.Ordinal);
        Assert.Contains("<4452414654> Tj", raw, StringComparison.Ordinal);
    }

    [Fact]
    public void TextWatermark_CanBeScopedAndClearedPerComposedPage() {
        byte[] bytes = PdfDocument.Create()
            .Watermark(PdfTestWatermarks.Text("GLOBAL", fontSize: 30, opacity: 0.16))
            .Page(page => {
                page.Watermark(PdfTestWatermarks.Text("SECTION", fontSize: 30, opacity: 0.16));
                page.Content(content => content.Column(column => column.Item().Paragraph(p => p.AddText("Section page"))));
            })
            .Page(page => {
                page.Watermark(null);
                page.Content(content => content.Column(column => column.Item().Paragraph(p => p.AddText("Clean page"))));
            })
            .ToBytes();

        string text = PdfReadDocument.Open(bytes).ExtractText();

        Assert.Contains("SECTION", text);
        Assert.DoesNotContain("GLOBAL", text);
    }

    [Fact]
    public void Watermark_ValidatesAndClonesCreationOptions() {
        var source = new PdfWatermarkOptions { Text = "Original", Opacity = 0.2, RotationDegrees = 20, FontSize = global::OfficeIMO.OfficeLength.Points(40) };
        var options = new PdfCreateOptions { Watermark = source };

        source.Text = "Changed by caller";
        PdfWatermarkOptions snapshot = options.Watermark!;
        snapshot.Text = "Changed";

        Assert.Equal("Original", options.Watermark!.Text);
        Assert.Throws<ArgumentException>(() => new PdfCreateOptions { Watermark = new PdfWatermarkOptions { Text = "" } });
        Assert.Throws<ArgumentOutOfRangeException>(() => new PdfCreateOptions { Watermark = new PdfWatermarkOptions { Opacity = 1.5 } });
        Assert.Throws<ArgumentOutOfRangeException>(() => new PdfCreateOptions { Watermark = new PdfWatermarkOptions { RotationDegrees = double.NaN } });
        Assert.Throws<ArgumentOutOfRangeException>(() => new PdfCreateOptions { Watermark = new PdfWatermarkOptions { Font = (PdfStandardFont)99 } });
        Assert.Throws<ArgumentException>(() => new PdfCreateOptions { Watermark = new PdfWatermarkOptions { TargetPages = OfficePageSelector.Parse("1") } });
        Assert.Throws<ArgumentException>(() => new PdfCreateOptions { FirstPageWatermark = new PdfWatermarkOptions { X = global::OfficeIMO.OfficeLength.Points(10) } });
        Assert.Throws<ArgumentException>(() => new PdfCreateOptions { EvenPageWatermark = new PdfWatermarkOptions { Y = global::OfficeIMO.OfficeLength.Points(10) } });
    }

    [Fact]
    public void ImageWatermark_RendersBehindContentWithOpacityAndRotation() {
        byte[] bytes = PdfDocument.Create()
            .Watermark(PdfTestWatermarks.Image(CreateMinimalRgbPng(), width: 120, height: 60, opacity: 0.2, rotationDegrees: -30))
            .H1("Image watermark proof")
            .Paragraph(p => p.AddText("Body content stays readable above the image watermark."))
            .ToBytes();

        string raw = PdfTestContentText.ReadDecoded(bytes);
        string stream = Assert.Single(GetPageContentStreams(bytes, pageNumber: 1));
        int imageDraw = stream.IndexOf("/Im", StringComparison.Ordinal);
        int firstTextBlock = stream.IndexOf("BT", StringComparison.Ordinal);

        Assert.Contains("/Subtype /Image", raw, StringComparison.Ordinal);
        Assert.Contains("/ExtGState", raw, StringComparison.Ordinal);
        Assert.Contains("/ca 0.2", raw, StringComparison.Ordinal);
        Assert.True(imageDraw >= 0, "Expected the image watermark XObject to be drawn.");
        Assert.True(firstTextBlock > imageDraw, "Expected body text to be emitted after the image watermark draw command.");
    }

    [Fact]
    public void ImageWatermark_CanBeScopedAndClearedPerComposedPage() {
        byte[] image = CreateMinimalRgbPng();
        byte[] bytes = PdfDocument.Create()
            .Watermark(PdfTestWatermarks.Image(image, width: 80, height: 80, opacity: 0.18))
            .Page(page => {
                page.Content(content => content.Column(column => column.Item().Paragraph(p => p.AddText("Marked page"))));
            })
            .Page(page => {
                page.Watermark(null);
                page.Content(content => content.Column(column => column.Item().Paragraph(p => p.AddText("Clean page"))));
            })
            .ToBytes();

        string firstPageStream = Assert.Single(GetPageContentStreams(bytes, pageNumber: 1));
        string secondPageStream = Assert.Single(GetPageContentStreams(bytes, pageNumber: 2));

        Assert.Contains("/Im", firstPageStream, StringComparison.Ordinal);
        Assert.DoesNotContain("/Im", secondPageStream, StringComparison.Ordinal);
    }

    [Fact]
    public void ImageWatermark_FirstAndEvenVariantsUseMatchingPageVariant() {
        byte[] image = CreateMinimalRgbPng();
        var options = new PdfCreateOptions {
            PageSetup = { DifferentFirstPage = true, DifferentOddAndEvenPages = true },
            Watermark = PdfTestWatermarks.Image(image, width: 20, height: 20, opacity: 0.18),
            FirstPageWatermark = PdfTestWatermarks.Image(image, width: 21, height: 21, opacity: 0.18),
            EvenPageWatermark = PdfTestWatermarks.Image(image, width: 22, height: 22, opacity: 0.18)
        };

        byte[] bytes = PdfDocument.Create(options)
            .Paragraph(p => p.AddText("Page one body."))
            .PageBreak()
            .Paragraph(p => p.AddText("Page two body."))
            .PageBreak()
            .Paragraph(p => p.AddText("Page three body."))
            .ToBytes();

        string firstPageStream = Assert.Single(GetPageContentStreams(bytes, pageNumber: 1));
        string secondPageStream = Assert.Single(GetPageContentStreams(bytes, pageNumber: 2));
        string thirdPageStream = Assert.Single(GetPageContentStreams(bytes, pageNumber: 3));

        Assert.Contains("21 0 0 21", firstPageStream, StringComparison.Ordinal);
        Assert.Contains("22 0 0 22", secondPageStream, StringComparison.Ordinal);
        Assert.Contains("20 0 0 20", thirdPageStream, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void WatermarkVariant_ReplacesInheritedWatermarkOfTheOtherKind(bool imageVariant) {
        byte[] image = CreateMinimalRgbPng();
        PdfWatermarkOptions text = PdfTestWatermarks.Text("GLOBAL", fontSize: 30, opacity: 0.18);
        PdfWatermarkOptions picture = PdfTestWatermarks.Image(image, width: 20, height: 20, opacity: 0.18);
        var options = new PdfCreateOptions {
            PageSetup = { DifferentFirstPage = true },
            Watermark = imageVariant ? text : picture,
            FirstPageWatermark = imageVariant ? picture : PdfTestWatermarks.Text("FIRST", fontSize: 30, opacity: 0.18)
        };

        byte[] bytes = PdfDocument.Create(options)
            .Paragraph(p => p.AddText("Page one body."))
            .PageBreak()
            .Paragraph(p => p.AddText("Page two body."))
            .ToBytes();

        PdfReadDocument read = PdfReadDocument.Open(bytes);
        string firstStream = Assert.Single(GetPageContentStreams(bytes, pageNumber: 1));
        string secondStream = Assert.Single(GetPageContentStreams(bytes, pageNumber: 2));
        Assert.DoesNotContain("GLOBAL", read.Pages[0].ExtractText(), StringComparison.Ordinal);
        Assert.Equal(imageVariant, firstStream.Contains("/Im", StringComparison.Ordinal));
        Assert.Equal(!imageVariant, read.Pages[0].ExtractText().Contains("FIRST", StringComparison.Ordinal));
        Assert.Equal(imageVariant, read.Pages[1].ExtractText().Contains("GLOBAL", StringComparison.Ordinal));
        Assert.Equal(!imageVariant, secondStream.Contains("/Im", StringComparison.Ordinal));
    }

    [Fact]
    public void Watermark_RejectedImageKeepsThePreviousWatermark() {
        var options = new PdfCreateOptions { Watermark = PdfTestWatermarks.Text("KEEP") };

        Assert.ThrowsAny<Exception>(() => options.Watermark = new PdfWatermarkOptions { ImageBytes = new byte[] { 1, 2, 3, 4 } });

        Assert.Equal("KEEP", options.Watermark!.Text);
        Assert.Null(options.Watermark.ImageBytes);
        Assert.Contains("KEEP", PdfReadDocument.Open(PdfDocument.Create(options).Paragraph(p => p.AddText("Body")).ToBytes()).ExtractText(), StringComparison.Ordinal);
    }

    [Fact]
    public void WatermarkVariants_DoNotEnableHeaderFooterVariantsByThemselves() {
        var options = new PdfCreateOptions {
            PageSetup = { Header = { Show = true, Format = "DEFAULT HEADER" } },
            FirstPageWatermark = PdfTestWatermarks.Text("FIRST", fontSize: 30, opacity: 0.18)
        };

        Assert.False(options.PageSetup.DifferentFirstPage);

        byte[] bytes = PdfDocument.Create(options)
            .Paragraph(p => p.AddText("First page body."))
            .PageBreak()
            .Paragraph(p => p.AddText("Second page body."))
            .ToBytes();

        string text = PdfReadDocument.Open(bytes).ExtractText();

        Assert.Contains("FIRST", text);
        Assert.Equal(2, Regex.Matches(text, "DEFAULT HEADER").Count);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void WatermarkVariants_FallBackToGlobalWatermarkWhenUnset(bool image) {
        var options = new PdfCreateOptions {
            PageSetup = { DifferentFirstPage = true, DifferentOddAndEvenPages = true },
            Watermark = image
                ? PdfTestWatermarks.Image(CreateMinimalRgbPng(), width: 20, height: 20, opacity: 0.18)
                : PdfTestWatermarks.Text("GLOBAL", fontSize: 30, opacity: 0.18)
        };

        byte[] bytes = PdfDocument.Create(options)
            .Paragraph(p => p.AddText("Page one body."))
            .PageBreak()
            .Paragraph(p => p.AddText("Page two body."))
            .PageBreak()
            .Paragraph(p => p.AddText("Page three body."))
            .ToBytes();

        string text = PdfReadDocument.Open(bytes).ExtractText();
        string firstPageStream = Assert.Single(GetPageContentStreams(bytes, pageNumber: 1));
        string secondPageStream = Assert.Single(GetPageContentStreams(bytes, pageNumber: 2));
        string thirdPageStream = Assert.Single(GetPageContentStreams(bytes, pageNumber: 3));

        Assert.Equal(image ? 0 : 3, Regex.Matches(text, "GLOBAL").Count);
        Assert.All(new[] { firstPageStream, secondPageStream, thirdPageStream }, stream => Assert.Equal(image, stream.Contains("/Im", StringComparison.Ordinal)));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void WatermarkVariants_CanSuppressInheritedFirstPageWatermark(bool image) {
        byte[] bytes = PdfDocument.Create()
            .Watermark(image
                ? PdfTestWatermarks.Image(CreateMinimalRgbPng(), width: 20, height: 20, opacity: 0.18)
                : PdfTestWatermarks.Text("GLOBAL", fontSize: 30, opacity: 0.18))
            .Page(page => {
                page.SuppressFirstPageWatermark();
                page.Content(content => content.Column(column => {
                    column.Item().Paragraph(p => p.AddText("First page body."));
                    column.Item().PageBreak();
                    column.Item().Paragraph(p => p.AddText("Second page body."));
                }));
            })
            .ToBytes();

        PdfReadDocument readDocument = PdfReadDocument.Open(bytes);
        string firstPageText = readDocument.Pages[0].ExtractText();
        string secondPageText = readDocument.Pages[1].ExtractText();
        string firstPageStream = Assert.Single(GetPageContentStreams(bytes, pageNumber: 1));
        string secondPageStream = Assert.Single(GetPageContentStreams(bytes, pageNumber: 2));

        Assert.DoesNotContain("GLOBAL", firstPageText, StringComparison.OrdinalIgnoreCase);
        Assert.Equal(!image, secondPageText.Contains("GLOBAL", StringComparison.OrdinalIgnoreCase));
        Assert.DoesNotContain("/Im", firstPageStream, StringComparison.Ordinal);
        Assert.Equal(image, secondPageStream.Contains("/Im", StringComparison.Ordinal));
    }

    [Fact]
    public void WatermarkSuppression_DoesNotEnableHeaderFooterVariantsByItself() {
        var options = new PdfCreateOptions {
            PageSetup = { Header = { Show = true, Format = "DEFAULT HEADER" } },
            Watermark = PdfTestWatermarks.Text("GLOBAL", fontSize: 30, opacity: 0.18)
        };

        byte[] bytes = PdfDocument.Create(options)
            .Page(page => {
                page.SuppressFirstPageWatermark();
                page.Content(content => content.Column(column => {
                    column.Item().Paragraph(p => p.AddText("First page body."));
                    column.Item().PageBreak();
                    column.Item().Paragraph(p => p.AddText("Second page body."));
                }));
            })
            .ToBytes();

        PdfReadDocument readDocument = PdfReadDocument.Open(bytes);
        string text = readDocument.ExtractText();
        string firstPageText = readDocument.Pages[0].ExtractText();

        Assert.False(options.PageSetup.DifferentFirstPage);
        Assert.Equal(2, Regex.Matches(text, "DEFAULT HEADER").Count);
        Assert.DoesNotContain("GLOBAL", firstPageText, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public void ImageWatermark_ValidatesAndClonesOptions() {
        byte[] image = CreateMinimalRgbPng();
        var options = new PdfCreateOptions { Watermark = PdfTestWatermarks.Image(image, width: 20, height: 10, opacity: 0.25, rotationDegrees: 15) };

        PdfWatermarkOptions snapshot = options.Watermark!;
        snapshot.Width = global::OfficeIMO.OfficeLength.Points(120);
        snapshot.ImageBytes![0] ^= 0xFF;

        Assert.Equal(20, options.Watermark!.Width.ToPoints());
        Assert.Equal(image, options.Watermark!.ImageBytes);
        Assert.Throws<ArgumentException>(() => new PdfCreateOptions { Watermark = PdfTestWatermarks.Image(Array.Empty<byte>(), 20, 10) });
        Assert.Throws<ArgumentOutOfRangeException>(() => new PdfCreateOptions { Watermark = PdfTestWatermarks.Image(image, 0, 10) });
        Assert.Throws<ArgumentOutOfRangeException>(() => new PdfCreateOptions { Watermark = PdfTestWatermarks.Image(image, 20, 0) });
        Assert.Throws<ArgumentOutOfRangeException>(() => new PdfCreateOptions { Watermark = PdfTestWatermarks.Image(image, 20, 10, opacity: 1.5) });
        Assert.Throws<ArgumentOutOfRangeException>(() => new PdfCreateOptions { Watermark = PdfTestWatermarks.Image(image, 20, 10, rotationDegrees: double.PositiveInfinity) });
    }


}
