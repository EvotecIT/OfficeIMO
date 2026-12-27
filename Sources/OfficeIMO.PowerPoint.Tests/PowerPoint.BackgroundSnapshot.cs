using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.PowerPoint;
using A = DocumentFormat.OpenXml.Drawing;
using Xunit;

namespace OfficeIMO.Tests;

public class PowerPointBackgroundSnapshotTests {
    [Fact]
    public void TilesShareOnePictureAndFollowADeclaredResolution() {
        byte[] picture = Convert.FromBase64String("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==");
        using PowerPointDocument presentation = PowerPointDocument.Create(new MemoryStream());
        PowerPointSlide slide = presentation.AddSlide();
        slide.SetBackgroundImage(new MemoryStream(picture));
        Assert.True(OfficeImageReader.TryIdentifyByContent(picture, null, out OfficeImageInfo info));
        slide.TileBackgroundImage(info, 200D, 200D, "tl", 0D, 0D);

        OfficeDrawingImage[] tiles = slide.CreateVisualSnapshot().Drawing.Elements.OfType<OfficeDrawingGroup>().SelectMany(group => group.InnerDrawing.Elements).OfType<OfficeDrawingImage>().ToArray();
        Assert.Equal(15, tiles.Length);
        Assert.All(tiles, tile => Assert.Same(tiles[0].EncodedBytes, tile.EncodedBytes));

        var fill = slide.PartRef.Root.Child(OfficeXmlNamespaces.PresentationML, "cSld").Child(OfficeXmlNamespaces.PresentationML, "bg")
            .Child(OfficeXmlNamespaces.PresentationML, "bgPr").Child(OfficeXmlNamespaces.DrawingML, "blipFill");
        fill.SetInt32Attribute("dpi", (int)Math.Round(info.DpiX / 2D));
        Assert.Equal(400D, slide.GetBackground().Tiles!.Width, 0);
        Assert.Empty(slide.GetBackground().Tiles!.Place(0.005D, 540D)!);
    }

    [Fact]
    public void GetBackground_ReturnsReusableSolidGradientAndImageSnapshots() {
        using var stream = new MemoryStream();
        using PowerPointDocument presentation = PowerPointDocument.Create(stream);
        PowerPointSlide slide = presentation.AddSlide();

        slide.BackgroundColor = OfficeColor.Parse("112233");
        PowerPointSlideBackground solid = slide.GetBackground();
        Assert.Equal(PowerPointSlideBackgroundKind.SolidColor, solid.Kind);
        Assert.Equal("112233", solid.Color?.ToRgbHex());

        slide.BackgroundGradient(OfficeColor.Parse("112233"), OfficeColor.Parse("445566"), 45D);
        PowerPointSlideBackground gradient = slide.GetBackground();
        Assert.Equal(PowerPointSlideBackgroundKind.LinearGradient, gradient.Kind);
        Assert.Equal("112233", gradient.GradientStartColor?.ToRgbHex());
        Assert.Equal("445566", gradient.GradientEndColor?.ToRgbHex());
        Assert.Equal(45D, gradient.GradientAngleDegrees);

        string imagePath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Images", "BackgroundImage.png");
        slide.BackgroundImage(imagePath);
        PowerPointSlideBackground image = slide.GetBackground();
        Assert.Equal(PowerPointSlideBackgroundKind.Image, image.Kind);
        Assert.Equal("image/png", image.ImageContentType);
        Assert.NotNull(image.ToBytes());
        byte[] imageBytes = image.ToBytes()!;
        Assert.True(imageBytes.Length > 0);

        imageBytes[0] = 0;
        Assert.NotEqual(0, image.ToBytes()![0]);
    }

    [Fact]
    public void Explicit_no_fill_replaces_local_fill_and_suppresses_inherited_background_after_reopen() {
        using var stream = new MemoryStream();
        using var presentation = PowerPointDocument.Create(stream);
        var slide = presentation.AddSlide();
        PowerPointPackageFixture.SetBackground(PowerPointPackageFixture.LayoutPart(slide),
            new DocumentFormat.OpenXml.Presentation.Background(
                new DocumentFormat.OpenXml.Presentation.BackgroundProperties(
                    new A.SolidFill(new A.RgbColorModelHex { Val = "FF0000" }))));
        slide.BackgroundGradient(OfficeColor.Parse("112233"), OfficeColor.Parse("445566"));
        slide.BackgroundNoFill();
        Assert.Equal(PowerPointSlideBackgroundKind.None, slide.GetBackground().Kind);
        Assert.Empty(presentation.ValidateWithSchema());
        using var saved = new MemoryStream(); presentation.Save(saved); saved.Position = 0;
        using var reopened = PowerPointDocument.Load(saved);
        Assert.Equal(PowerPointSlideBackgroundKind.None, reopened.Slides[0].GetBackground().Kind);
        Assert.IsType<A.NoFill>(Assert.Single(PowerPointPackageFixture.ReadSlideMarkup(reopened.Slides[0]).CommonSlideData!.Background!.BackgroundProperties!.ChildElements));
    }

    [Fact]
    public void GetBackground_PreservesImageSourceCrop() {
        using var stream = new MemoryStream();
        using PowerPointDocument presentation = PowerPointDocument.Create(stream);
        PowerPointSlide slide = presentation.AddSlide();
        string imagePath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Images", "BackgroundImage.png");
        slide.BackgroundImage(imagePath);
        var background = PowerPointPackageFixture.ReadSlideMarkup(slide).CommonSlideData!.Background!;
        A.BlipFill blipFill = background.BackgroundProperties!.GetFirstChild<A.BlipFill>()!;
        blipFill.SourceRectangle = new A.SourceRectangle {
            Left = 25000,
            Top = 10000,
            Right = 5000,
            Bottom = 15000
        };

        PowerPointPackageFixture.SetBackground(slide.PartRef, background);
        PowerPointSlideBackground image = slide.GetBackground();

        Assert.Equal(PowerPointSlideBackgroundKind.Image, image.Kind);
        Assert.True(image.ImageCrop.HasCrop);
        Assert.Equal(0.25D, image.ImageCrop.Left);
        Assert.Equal(0.1D, image.ImageCrop.Top);
        Assert.Equal(0.05D, image.ImageCrop.Right);
        Assert.Equal(0.15D, image.ImageCrop.Bottom);
    }
}
