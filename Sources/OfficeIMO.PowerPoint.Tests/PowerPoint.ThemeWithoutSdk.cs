using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.PowerPoint;
using Xunit;
using A = DocumentFormat.OpenXml.Drawing;
using P = DocumentFormat.OpenXml.Presentation;

namespace OfficeIMO.Tests;

public class PowerPointThemeWithoutSdkTests {
    [Fact]
    public void ASlideColorOverrideKeepsTheMasterThemeNameAndFonts() {
        using var presentation = PowerPointDocument.Load(new MemoryStream(CreateDeckWithRedOverrideOnSecondSlide()));

        OfficeTheme[] themes = presentation.Slides.Select(slide => slide.AuthoringTheme).ToArray();
        Assert.Equal(OfficeColor.Parse("FF0000"), themes[1].Palette.Accent1);
        Assert.NotEqual(themes[0].Palette.Accent1, themes[1].Palette.Accent1);
        Assert.Equal(themes[0].Fonts.Heading.Family, themes[1].Fonts.Heading.Family);
        Assert.Equal(themes[0].Name, themes[1].Name);
    }

    [Fact]
    public void AThemeColorWithoutASlotIsWrittenWithoutOpeningTheSdk() {
        using var presentation = PowerPointDocument.Load(new MemoryStream(CreateDeckWithRedOverrideOnSecondSlide()));
        PowerPointTextRun run = presentation.Slides[1].TextBoxes.Single().Paragraphs[0].Runs[0];

        run.Color = OfficeColor.Success;

        Assert.NotNull(run.Color);
    }

    private static byte[] CreateDeckWithRedOverrideOnSecondSlide() {
        byte[] source;
        using (var presentation = PowerPointDocument.Create()) {
            presentation.AddSlide().AddTextBox("First");
            presentation.AddSlide().AddTextBox("Second");
            source = presentation.ToBytes();
        }
        using var stream = new MemoryStream();
        stream.Write(source, 0, source.Length);
        using (PresentationDocument document = PresentationDocument.Open(stream, true)) {
            PresentationPart part = document.PresentationPart!;
            string id = part.Presentation!.SlideIdList!.Elements<P.SlideId>().ElementAt(1).RelationshipId!.Value!;
            var slide = (SlidePart)part.GetPartById(id);
            var colors = (A.ColorScheme)slide.SlideLayoutPart!.SlideMasterPart!.ThemePart!.Theme!.ThemeElements!.ColorScheme!.CloneNode(true);
            colors.Accent1Color = new A.Accent1Color(new A.RgbColorModelHex { Val = "FF0000" });
            slide.AddNewPart<ThemeOverridePart>().ThemeOverride = new A.ThemeOverride(colors);
        }
        return stream.ToArray();
    }
}
