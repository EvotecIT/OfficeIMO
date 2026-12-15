using OfficeIMO.Core.Internal.OpenXml;
using DocumentFormat.OpenXml.Validation;
using OfficeIMO.Drawing;
using OfficeIMO.PowerPoint;
using Xunit;
using A = DocumentFormat.OpenXml.Drawing;

namespace OfficeIMO.Tests;

public sealed class PowerPointBackgroundColorTests {
    [Fact]
    public void SemanticBackgroundKeepsItsNativeThemeReferenceAfterSave() {
        using var document = PowerPointDocument.Create(options: new PowerPointCreateOptions { PersistenceMode = DocumentPersistenceMode.Explicit });
        var slide = document.AddSlide();
        slide.BackgroundColor(OfficeColor.Accent1);
        using var authored = PowerPointPackageFixture.Open(document);
        var fill = authored.PresentationPart!.SlideParts.Single().Slide.CommonSlideData!
            .Background!.BackgroundProperties!.GetFirstChild<A.SolidFill>()!;
        Assert.Equal(A.SchemeColorValues.Accent1, fill.SchemeColor!.Val!.Value);
        Assert.Null(fill.RgbColorModelHex);
        document.ThemeColor(OfficeColorRole.Accent1, OfficeColor.Parse("123456"));
        Assert.Equal("123456", slide.GetBackground().Color?.ToRgbHex());
        using var input = new MemoryStream(document.ToBytes());
        using var reopened = PowerPointDocument.Load(input);
        Assert.Equal("123456", reopened.Slides[0].GetBackground().Color?.ToRgbHex());
        using var package = PowerPointPackageFixture.Open(input.ToArray());
        Assert.Empty(new OpenXmlValidator().Validate(package));
    }

    [Fact]
    public void LiteralBackgroundRetainsTransparencyThroughTheNativePackage() {
        using var document = PowerPointDocument.Create(options: new PowerPointCreateOptions { PersistenceMode = DocumentPersistenceMode.Explicit });
        var slide = document.AddSlide();
        slide.BackgroundColor(OfficeColor.FromRgba(17, 34, 51, 128));
        Assert.Equal("11223380", slide.GetBackground().Color?.ToHex());
        using var input = new MemoryStream(document.ToBytes());
        using var reopened = PowerPointDocument.Load(input);
        Assert.Equal("11223380", reopened.Slides[0].GetBackground().Color?.ToHex());
        using var package = PowerPointPackageFixture.Open(input.ToArray());
        Assert.Empty(new OpenXmlValidator().Validate(package));
    }

    [Fact]
    public void ClearingSolidGradientNoFillAndImageBackgroundsRestoresInheritance() {
        using var document = PowerPointDocument.Create(options: new PowerPointCreateOptions { PersistenceMode = DocumentPersistenceMode.Explicit });
        var slide = document.AddSlide();
        var inherited = document.AddSlide().GetBackground();
        Action[] backgrounds = [
            () => slide.BackgroundColor(OfficeColor.Accent2),
            () => slide.BackgroundGradient(OfficeColor.Parse("112233"), OfficeColor.Parse("445566")),
            () => slide.BackgroundNoFill(),
            () => {
                using var pixel = new MemoryStream(Convert.FromBase64String("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII="));
                slide.BackgroundImage(pixel, OfficeImageFormat.Png);
            }
        ];
        foreach (var background in backgrounds) {
            background();
            slide.ClearBackground();
            const int p = OfficeXmlNamespaces.PresentationML;
            Assert.True(slide.PartRef.Root.Child(p, "cSld").Child(p, "bg").IsNone);
            Assert.Equal(inherited.Kind, slide.GetBackground().Kind);
            Assert.Equal(inherited.Color, slide.GetBackground().Color);
            Assert.Empty(slide.PartRef.RelatedParts(OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "image"));
        }
    }
}
