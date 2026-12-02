using OfficeIMO.PowerPoint;
using A = DocumentFormat.OpenXml.Drawing;
using Xunit;

namespace OfficeIMO.Tests;

public class PowerPointBackgroundSnapshotTests {
    [Fact]
    public void GetBackground_ReturnsReusableSolidGradientAndImageSnapshots() {
        using var stream = new MemoryStream();
        using PowerPointDocument presentation = PowerPointDocument.Create(stream);
        PowerPointSlide slide = presentation.AddSlide();

        slide.BackgroundColor = OfficeColor.Parse("112233");
        PowerPointSlideBackground solid = slide.GetBackground();
        Assert.Equal(PowerPointSlideBackgroundKind.SolidColor, solid.Kind);
        Assert.Equal("112233", solid.Color);

        slide.SetBackgroundGradient(OfficeColor.Parse("112233"), OfficeColor.Parse("445566"), 45D);
        PowerPointSlideBackground gradient = slide.GetBackground();
        Assert.Equal(PowerPointSlideBackgroundKind.LinearGradient, gradient.Kind);
        Assert.Equal("112233", gradient.GradientStartColor);
        Assert.Equal("445566", gradient.GradientEndColor);
        Assert.Equal(45D, gradient.GradientAngleDegrees);

        string imagePath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Images", "BackgroundImage.png");
        slide.SetBackgroundImage(imagePath);
        PowerPointSlideBackground image = slide.GetBackground();
        Assert.Equal(PowerPointSlideBackgroundKind.Image, image.Kind);
        Assert.Equal("image/png", image.ImageContentType);
        Assert.NotNull(image.ImageBytes);
        byte[] imageBytes = image.ImageBytes!;
        Assert.True(imageBytes.Length > 0);

        imageBytes[0] = 0;
        Assert.NotEqual(0, image.ImageBytes![0]);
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
        slide.SetBackgroundGradient(OfficeColor.Parse("112233"), OfficeColor.Parse("445566"));
        slide.SetBackgroundNoFill();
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
        slide.SetBackgroundImage(imagePath);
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
        Assert.True(image.HasImageCrop);
        Assert.Equal(0.25D, image.ImageCropLeft);
        Assert.Equal(0.1D, image.ImageCropTop);
        Assert.Equal(0.05D, image.ImageCropRight);
        Assert.Equal(0.15D, image.ImageCropBottom);
    }
}
