using OfficeIMO.PowerPoint;
using Xunit;

namespace OfficeIMO.Tests;

public class PowerPointRichRunNativeTextFormattingTests {
    [Fact]
    public void ParagraphAndCopiedStyleWriteExactDecorationsToRuns() {
        using var document = PowerPointDocument.Create();
        var slide = document.AddSlide(PowerPointSlideLayoutType.Blank);
        var direct = slide.AddTextBox("Direct").Paragraphs.Single();
        direct.AddText(" second");
        direct.UnderlineStyle(OfficeTextDecorationStyle.Wavy).StrikethroughStyle(OfficeTextDecorationStyle.Double);
        var style = PowerPointTextStyle.Body.WithStrikethroughStyle(OfficeTextDecorationStyle.Double)
            .WithUnderlineStyle(OfficeTextDecorationStyle.Wavy).WithBold(true).WithStrikethrough(true);
        style.Apply(slide.AddTextBox("Styled").Paragraphs.Single());
        using var saved = new MemoryStream(document.ToBytes());
        using var reopened = PowerPointDocument.Load(saved);
        var runs = reopened.Slides.Single().TextBoxes.SelectMany(box => box.Paragraphs.Single().Runs).ToArray();
        Assert.Equal(3, runs.Length);
        Assert.All(runs, run => {
            Assert.Equal(OfficeTextDecorationStyle.Wavy, run.UnderlineStyle);
            Assert.Equal(OfficeTextDecorationStyle.Double, run.StrikethroughStyle);
        });
    }

    [Fact]
    public void TextColorsRetainNativeThemeSlotsAfterReopening() {
        var colors = new[] {
            OfficeColor.Background, OfficeColor.Background2, OfficeColor.Text, OfficeColor.TextMuted,
            OfficeColor.Accent1, OfficeColor.Accent2, OfficeColor.Accent3, OfficeColor.Accent4,
            OfficeColor.Accent5, OfficeColor.Accent6, OfficeColor.Hyperlink, OfficeColor.FollowedHyperlink
        };
        using var document = PowerPointDocument.Create();
        var slide = document.AddSlide(PowerPointSlideLayoutType.Blank);
        foreach (var color in colors) {
            var run = slide.AddTextBox("Theme").Paragraphs.Single().Runs.Single();
            run.Color = color;
            run.BackgroundColor = color;
            Assert.Equal(color, run.Color);
            Assert.Equal(color, run.BackgroundColor);
        }
        using var saved = new MemoryStream(document.ToBytes());
        using var reopened = PowerPointDocument.Load(saved);
        var runs = reopened.Slides.Single().TextBoxes.Select(box => box.Paragraphs.Single().Runs.Single()).ToArray();
        Assert.Equal(colors.Length, runs.Length);
        for (int i = 0; i < colors.Length; i++) {
            Assert.Equal(colors[i], runs[i].Color);
            Assert.Equal(colors[i], runs[i].BackgroundColor);
        }
    }

    [Fact]
    public void RichRunNativeStylesRoundTripWithoutBooleanFlattening() {
        string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".pptx");
        try {
            using (PowerPointDocument presentation = PowerPointDocument.Create(path)) {
                PowerPointTextRun authoredRun = presentation.AddSlide().AddTextBox("Styled")
                    .Paragraphs.Single().Runs.Single();
                authoredRun.Bold = true;
                authoredRun.Italic = true;
                authoredRun.UnderlineStyle = OfficeTextDecorationStyle.WavyDouble;
                authoredRun.StrikethroughStyle = OfficeTextDecorationStyle.Double;
                authoredRun.Bold(value: true).Italic(value: true).Underline(value: true).Strikethrough(value: true);
                new PowerPointTextStyle(strikethrough: true).WithUnderline(true).Apply(authoredRun);
                Assert.Equal(OfficeTextDecorationStyle.Double, PowerPointTextStyle.Body
                    .WithUnderlineStyle(OfficeTextDecorationStyle.Double).WithUnderline(true).UnderlineStyle);
                authoredRun.Capitalization = OfficeCapitalization.SmallCaps;
                authoredRun.Superscript();
                authoredRun.FontFamily = "Aptos";
                authoredRun.FontSize = global::OfficeIMO.OfficeLength.Points(14.5D);
                authoredRun.Color = OfficeColor.Parse("336699");
                authoredRun.TransformTextCase(OfficeIMO.Drawing.OfficeTextCase.ToggleCase);
                presentation.Save();
            }

            using PowerPointDocument reopened = PowerPointDocument.Load(path);
            PowerPointTextRun actual = reopened.Slides.Single().TextBoxes.Single()
                .Paragraphs.Single().Runs.Single();
            Assert.Equal("sTYLED", actual.Text);
            Assert.True(actual.Bold);
            Assert.True(actual.Italic);
            Assert.True(actual.Underline);
            Assert.Equal(OfficeTextDecorationStyle.WavyDouble, actual.UnderlineStyle);
            Assert.True(actual.Strikethrough);
            Assert.Equal(OfficeTextDecorationStyle.Double, actual.StrikethroughStyle);
            Assert.Equal(OfficeCapitalization.SmallCaps, actual.Capitalization);
            Assert.Equal(30D, actual.BaselinePercent);
            Assert.Equal("Aptos", actual.FontFamily);
            Assert.Equal(14.5D, actual.FontSize?.ToPoints());
            Assert.Equal(OfficeColor.Parse("336699"), actual.Color);
        } finally {
            if (File.Exists(path)) File.Delete(path);
        }
    }

    [Fact]
    public void BaselineRejectsOutOfRangeValues() {
        using PowerPointDocument presentation = PowerPointDocument.Create();
        PowerPointTextRun run = presentation.AddSlide().AddTextBox("Styled")
            .Paragraphs.Single().Runs.Single();

        Assert.Throws<ArgumentOutOfRangeException>(() => run.BaselinePercent = 100.1D);
        Assert.Throws<ArgumentOutOfRangeException>(() => run.BaselinePercent = double.NaN);
    }

    [Fact]
    public void SetBaselineWritesAnExplicitNormalValue() {
        using PowerPointDocument presentation = PowerPointDocument.Create();
        PowerPointTextRun run = presentation.AddSlide().AddTextBox("Styled")
            .Paragraphs.Single().Runs.Single();
        run.Superscript();

        run.Baseline();

        Assert.Equal(0D, run.BaselinePercent);
    }
}
