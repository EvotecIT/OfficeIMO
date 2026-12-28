using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Drawing;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Pdf;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.Pdf;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class PowerPointPictureColorTests {
    private const int A = OfficeXmlNamespaces.DrawingML;

    private static readonly OfficeColor Source = OfficeColor.Parse("4080C0");

    [Fact]
    public void ImagesAndPdfShowTheColorChangesOfPictures() {
        using PowerPointDocument presentation = CreateDeck(out PowerPointSlide slide);
        Add(0).Grayscale = true;
        Add(1).BlackWhiteThreshold = 50;
        Add(2).LuminanceBrightness = 30;
        PowerPointImage washedOut = Add(3);
        washedOut.LuminanceBrightness = 70;
        washedOut.LuminanceContrast = -70;
        AddDuotone(Blip(Add(4).XmlElement.Child(OfficeXmlNamespaces.PresentationML, "blipFill")));
        Add(5).TransparentColor = Source;
        Add(6).RecolorColor = OfficeColor.Parse("00FF00");
        byte[] white = new OfficeRasterImage(4, 4, OfficeColor.White).ToBytes(OfficeImageExportFormat.Png);
        slide.AddImage(white, OfficeLength.Points(720), OfficeLength.Points(20), OfficeLength.Points(60), OfficeLength.Points(60)).BlackWhiteThreshold = 100;
        AddDuotone(Blip(slide.PartRef.Root.Child(OfficeXmlNamespaces.PresentationML, "cSld").Child(OfficeXmlNamespaces.PresentationML, "bg")
            .Child(OfficeXmlNamespaces.PresentationML, "bgPr").Child(A, "blipFill")));

        AssertColors(presentation, (50, 50, "777777"), (150, 50, "000000"), (250, 50, "66A6E6"), (350, 50, "C6D9EC"), (450, 50, "770000"),
            (550, 50, "770000"), (650, 50, "00FF00"), (750, 50, "FFFFFF"), (900, 500, "770000"));

        PowerPointImage Add(int index) => slide.AddImage(Picture(), OfficeLength.Points(20 + index * 100), OfficeLength.Points(20), OfficeLength.Points(60), OfficeLength.Points(60));
    }

    [Fact]
    public void TheShadedSidesOfAShapeKeepTheTransparentAreasOfItsPicture() {
        using PowerPointDocument presentation = CreateDeck(out PowerPointSlide slide);
        slide.BackgroundColor = OfficeColor.White;
        // The lower half of the picture is transparent.
        PowerPointImage cube = slide.AddImage(Picture(transparentFrom: 10), OfficeLength.Points(100), OfficeLength.Points(100), OfficeLength.Points(200), OfficeLength.Points(200));
        cube.XmlElement.Child(OfficeXmlNamespaces.PresentationML, "spPr").Child(A, "prstGeom").SetAttribute("prst", "cube");

        AssertColors(presentation, (170, 180, "4080C0"), (275, 170, "33669A"), (170, 250, "FFFFFF"), (275, 240, "FFFFFF"), (110, 110, "FFFFFF"));
    }

    [Fact]
    public void PictureAndPatternFillsReachTheTailOfACallout() {
        using PowerPointDocument presentation = CreateDeck(out PowerPointSlide slide);
        slide.BackgroundColor = OfficeColor.White;
        Add(100).Fill = OfficeShapeFill.Picture(Picture());
        Add(400).Fill = OfficeShapeFill.Patterned(OfficePresetPatternType.Percent50, Source, Source);

        AssertColors(presentation, (150, 150, "4080C0"), (160, 208, "4080C0"), (250, 208, "FFFFFF"), (450, 150, "4080C0"), (460, 208, "4080C0"), (550, 208, "FFFFFF"));

        PowerPointAutoShape Add(double left) => slide.AddShape(OfficePresetShapeType.WedgeRectangleCallout, OfficeLength.Points(left), OfficeLength.Points(100), OfficeLength.Points(200), OfficeLength.Points(100));
    }

    [Fact]
    public void AnSvgPictureStaysWhenTheLimitExcludesItsRasterCopy() {
        using PowerPointDocument presentation = CreateDeck(out PowerPointSlide slide);
        slide.BackgroundColor = OfficeColor.White;
        byte[] svg = System.Text.Encoding.UTF8.GetBytes("<svg xmlns='http://www.w3.org/2000/svg' width='10' height='10'><rect width='10' height='10' fill='#4080C0'/></svg>");
        slide.AddImage(svg, OfficeLength.Points(100), OfficeLength.Points(100), OfficeLength.Points(200), OfficeLength.Points(200)).Grayscale = true;

        var export = presentation.SaveAsPdf(new MemoryStream(), new PowerPointPdfExportOptions { LossPolicy = OfficeLossPolicy.Report, MaxTotalEmbeddedImageBytes = svg.Length });

        Assert.DoesNotContain(export.Diagnostics, diagnostic => diagnostic.Code == "unsupported-picture");
        Assert.Single(export.Diagnostics, diagnostic => diagnostic.Message.Contains("'grayscl' recoloring"));
    }

    [Fact]
    public void ThePhotographOnAShadedSideKeepsItsType() {
        using PowerPointDocument presentation = CreateDeck(out PowerPointSlide slide);
        slide.BackgroundColor = OfficeColor.White;
        byte[] photograph = new OfficeRasterImage(16, 16, Source).ToBytes(OfficeImageExportFormat.Jpeg);
        PowerPointImage cube = slide.AddImage(photograph, OfficeLength.Points(100), OfficeLength.Points(100), OfficeLength.Points(200), OfficeLength.Points(200));
        cube.XmlElement.Child(OfficeXmlNamespaces.PresentationML, "spPr").Child(A, "prstGeom").SetAttribute("prst", "cube");
        OfficeXmlNode blip = Blip(cube.XmlElement.Child(OfficeXmlNamespaces.PresentationML, "blipFill"));
        blip.Append(blip.CreateElement(A, "alphaModFix")).SetAttribute("amt", "50000");

        string svg = System.Text.Encoding.UTF8.GetString(slide.ToImage(new PowerPointImageExportOptions { Format = OfficeImageExportFormat.Svg }).Bytes);

        Assert.Contains("data:image/jpeg", svg);
        Assert.DoesNotContain("data:image/png", svg);
    }

    [Fact]
    public void TheImageLimitCountsTheStoredBackground() {
        using PowerPointDocument presentation = CreateDeck(out PowerPointSlide slide);
        // The coarse photograph grows when it is written again in other colors.
        var image = new OfficeRasterImage(64, 64);
        for (int y = 0; y < 64; y++) for (int x = 0; x < 64; x++) image.SetPixel(x, y, OfficeColor.FromRgb(200, 0, 0));
        byte[] stored = image.ToBytes(OfficeImageExportFormat.Jpeg, new OfficeRasterEncodingOptions { Jpeg = new OfficeJpegEncodeOptions { Quality = 1 } });
        slide.SetBackgroundImage(new MemoryStream(stored));
        AddDuotone(Blip(slide.PartRef.Root.Child(OfficeXmlNamespaces.PresentationML, "cSld").Child(OfficeXmlNamespaces.PresentationML, "bg")
            .Child(OfficeXmlNamespaces.PresentationML, "bgPr").Child(A, "blipFill")));

        Assert.DoesNotContain(slide.ToImage(new PowerPointImageExportOptions { MaxTotalEmbeddedImageBytes = stored.Length }).Diagnostics,
            diagnostic => diagnostic.Code == OfficeDiagnosticCodes.EmbeddedImageLimit || diagnostic.LossKind == OfficeConversionLossKind.Omission);
    }

    [Theory]
    [InlineData(true)] // vector pictures have no pixels to change
    [InlineData(false)] // an effect that is not supported
    public void ABackgroundThatKeepsItsStoredColorsIsReported(bool vector) {
        using PowerPointDocument presentation = CreateDeck(out PowerPointSlide slide);
        if (vector) slide.SetBackgroundImage(new MemoryStream(System.Text.Encoding.UTF8.GetBytes(
            "<svg xmlns='http://www.w3.org/2000/svg' width='20' height='20'><rect width='20' height='20' fill='#4080C0'/></svg>")));
        OfficeXmlNode blip = Blip(slide.PartRef.Root.Child(OfficeXmlNamespaces.PresentationML, "cSld").Child(OfficeXmlNamespaces.PresentationML, "bg")
            .Child(OfficeXmlNamespaces.PresentationML, "bgPr").Child(A, "blipFill"));
        if (vector) AddDuotone(blip);
        else blip.Append(blip.CreateElement(A, "hsl"));

        foreach (IEnumerable<OfficeDiagnostic> diagnostics in new[] { slide.ToImage().Diagnostics, presentation.SaveAsPdf(new MemoryStream(),
                     new PowerPointPdfExportOptions { LossPolicy = OfficeLossPolicy.Report }).Diagnostics })
            Assert.Equal(OfficeConversionLossKind.Approximation, Assert.Single(diagnostics, IsBackground).LossKind);

        // A picture that is left out has no colors to report.
        blip.Parent.Append(blip.CreateElement(A, "tile")).SetAttribute("flip", "x");
        Assert.Equal(OfficeConversionLossKind.Omission, Assert.Single(slide.ToImage().Diagnostics, IsBackground).LossKind);

        static bool IsBackground(OfficeDiagnostic diagnostic) => diagnostic.Code == PowerPointImageExportDiagnosticCodes.UnsupportedSlideBackground;
    }

    [Fact]
    public void EveryPresetShapeIsDrawn() {
        using PowerPointDocument presentation = CreateDeck(out PowerPointSlide slide);
        foreach (OfficePresetShapeType preset in Enum.GetValues(typeof(OfficePresetShapeType)))
            slide.AddShape(preset, OfficeLength.Points(100), OfficeLength.Points(100), OfficeLength.Points(200), OfficeLength.Points(100));

        Assert.DoesNotContain(slide.ToImage().Diagnostics, diagnostic => diagnostic.Message.Contains("preset geometry"));
    }

    private static PowerPointDocument CreateDeck(out PowerPointSlide slide) {
        PowerPointDocument presentation = PowerPointDocument.Create(new MemoryStream());
        presentation.SlideSize.Size(OfficeLength.Points(960), OfficeLength.Points(540));
        slide = presentation.AddSlide();
        slide.SetBackgroundImage(new MemoryStream(Picture()));
        return presentation;
    }

    private static byte[] Picture(int transparentFrom = 20) {
        var image = new OfficeRasterImage(20, 20);
        for (int y = 0; y < 20; y++) for (int x = 0; x < 20; x++) image.SetPixel(x, y, y < transparentFrom ? Source : OfficeColor.FromRgba(0, 0, 0, 0));
        return image.ToBytes(OfficeImageExportFormat.Png);
    }

    private static OfficeXmlNode Blip(OfficeXmlNode fill) => fill.Child(A, "blip");

    private static void AddDuotone(OfficeXmlNode blip) {
        OfficeXmlNode duotone = blip.Append(blip.CreateElement(A, "duotone"));
        duotone.Append(duotone.CreateElement(A, "prstClr")).SetAttribute("val", "black");
        duotone.Append(duotone.CreateElement(A, "srgbClr")).SetAttribute("val", "FF0000");
    }

    private static void AssertColors(PowerPointDocument presentation, params (int X, int Y, string Color)[] points) {
        OfficeImageExportResult image = presentation.Slides[0].ToImage();
        Assert.DoesNotContain(image.Diagnostics, diagnostic => diagnostic.Message.Contains("recoloring"));
        PdfDocument pdf = PdfDocument.Load(new MemoryStream(presentation.ToPdf().ToBytes()));
        foreach (byte[] png in new[] { image.Bytes, pdf.ToImages()[0].Bytes }) {
            Assert.True(OfficePngReader.TryDecode(png, out OfficeRasterImage? raster));
            double scale = raster!.Width / 960D;
            foreach ((int x, int y, string color) in points) {
                OfficeColor actual = raster.GetPixel((int)(x * scale), (int)(y * scale)), wanted = OfficeColor.Parse(color);
                Assert.True(Math.Abs(actual.R - wanted.R) <= 2 && Math.Abs(actual.G - wanted.G) <= 2 && Math.Abs(actual.B - wanted.B) <= 2,
                    $"{actual.ToRgbHex()} instead of {color} at {x}, {y}");
            }
        }
    }
}
