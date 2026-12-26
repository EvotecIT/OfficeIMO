using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Word {
    // The colors Word stores and paints for these theme colors. It rounds some channels down.
    [Theory]
    [InlineData("5B9BD5", null, "BF", "2E74B5")]
    [InlineData("F79646", null, "BF", "E36C0A")]
    [InlineData("1F497D", "99", null, "548DD4")]
    public void ThemeShadeAndTintKeepTheHueAsWordDoes(string theme, string? tint, string? shade, string expected) {
        OfficeColor actual = WordRunFormatting.ApplyWordThemeTransforms(OfficeColor.Parse(theme), tint, shade), word = OfficeColor.Parse(expected);
        Assert.InRange(actual.R - word.R, 0, 1);
        Assert.InRange(actual.G - word.G, 0, 1);
        Assert.InRange(actual.B - word.B, 0, 1);
    }

    [Fact]
    public void RunShadingFillColor_ClearsThemeFillAttributes() {
        using WordDocument document = WordDocument.Create();
        WordParagraph paragraph = document.AddParagraph("Themed");
        paragraph.BackgroundColor = OfficeColor.Parse("FFFFFF");
        paragraph.EditRun(run => {
            Shading themed = run.RunProperties!.Shading!;
            themed.ThemeFill = ThemeColorValues.Accent1;
            themed.ThemeFillTint = "33";
            themed.ThemeFillShade = "66";
        });

        paragraph.BackgroundColor = OfficeColor.Parse("ABCDEF");

        Assert.Equal(OfficeColor.Parse("ABCDEF"), paragraph.BackgroundColor);
        Shading shading = paragraph.RunXml()!.RunProperties!.Shading!;
        Assert.Equal("ABCDEF", shading.Fill?.Value);
        Assert.Null(shading.ThemeFill);
        Assert.Null(shading.ThemeFillTint);
        Assert.Null(shading.ThemeFillShade);
    }

    [Fact]
    public void RunShadingFillColor_DisabledPatternIgnoresStaleFill() {
        using WordDocument document = WordDocument.Create();
        WordParagraph paragraph = document.AddParagraph("Disabled");
        paragraph.BackgroundColor = OfficeColor.Parse("FF0000");
        paragraph.EditRun(run => run.RunProperties!.Shading!.Val = ShadingPatternValues.Nil);

        Assert.Null(paragraph.BackgroundColor);
        Assert.Null(paragraph.BackgroundColor);

        using MemoryStream stream = new System.IO.MemoryStream(document.ToBytes());
        stream.Position = 0;
        using WordDocument reloaded = WordDocument.Load(stream);
        WordParagraph reloadedParagraph = Assert.Single(
            reloaded.Paragraphs,
            candidate => candidate.Text == "Disabled");

        Assert.Null(reloadedParagraph.BackgroundColor);
        Assert.Null(reloadedParagraph.BackgroundColor);

        reloadedParagraph.BackgroundColor = OfficeColor.Parse("00FF00");

        Assert.Equal(OfficeColor.Parse("00FF00"), reloadedParagraph.BackgroundColor);
        Assert.Equal(ShadingPatternValues.Clear, reloadedParagraph.RunXml()!.RunProperties!.Shading!.Val?.Value);
    }

    [Fact]
    public void RunShadingFillColor_AutomaticFillReturnsNull() {
        using WordDocument document = WordDocument.Create();
        WordParagraph paragraph = document.AddParagraph("Automatic");

        paragraph.RunShadingFillValue = "auto";

        Assert.Equal("AUTO", paragraph.RunShadingFillValue);
        Assert.Null(paragraph.BackgroundColor);

        using MemoryStream stream = new System.IO.MemoryStream(document.ToBytes());
        stream.Position = 0;
        using WordDocument reloaded = WordDocument.Load(stream);
        WordParagraph reloadedParagraph = Assert.Single(
            reloaded.Paragraphs,
            candidate => candidate.Text == "Automatic");

        Assert.Equal("AUTO", reloadedParagraph.RunShadingFillValue);
        Assert.Null(reloadedParagraph.BackgroundColor);
    }
}
