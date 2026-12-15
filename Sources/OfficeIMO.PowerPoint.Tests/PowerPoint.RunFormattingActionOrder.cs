using DocumentFormat.OpenXml.Validation;
using OfficeIMO.PowerPoint;
using Xunit;
using A = DocumentFormat.OpenXml.Drawing;

namespace OfficeIMO.Tests;

public class PowerPointRunFormattingActionOrderTests {
    [Theory]
    [InlineData(false, false)]
    [InlineData(false, true)]
    [InlineData(true, false)]
    [InlineData(true, true)]
    public void FormattingAndActionsRemainValidInEitherOrder(bool tableCell, bool actionsFirst) {
        using var presentation = PowerPointDocument.Create();
        PowerPointSlide slide = presentation.AddSlide();
        PowerPointTextRun run;
        if (tableCell) {
            PowerPointTableCell cell = slide.AddTable(1, 1, new PowerPointTableOptions { Left = global::OfficeIMO.OfficeLength.Points(20), Top = global::OfficeIMO.OfficeLength.Points(20), Width = global::OfficeIMO.OfficeLength.Points(300), Height = global::OfficeIMO.OfficeLength.Points(80) }).GetCell(0, 0);
            cell.Text = "Linked label";
            run = cell.Runs.Single();
        } else {
            run = slide.AddTextBox("Linked label").Paragraphs.Single().Runs.Single();
        }

        if (actionsFirst) run.Hyperlink("https://example.test/linked-label");
        run.MouseOverStopsSound(true);
        run.FontFamily = "Aptos";
        run.BackgroundColor = OfficeColor.Parse("FFFF00");
        run.Color = OfficeColor.Parse("FFFFFF");
        // Replacing the link must preserve the formatting and mouse-over action as well.
        run.Hyperlink("https://example.test/final-label");

        using var stream = new MemoryStream();
        presentation.Save(stream);
        stream.Position = 0;
        using var reopened = PowerPointDocument.Load(stream);
        Assert.Empty(PowerPointPackageFixture.Validate(reopened));
        PowerPointSlide actualSlide = reopened.Slides.Single();
        PowerPointTextRun actual = tableCell
            ? actualSlide.Tables.Single().GetCell(0, 0).Runs.Single()
            : actualSlide.TextBoxes.Single().Paragraphs.Single().Runs.Single();
        Assert.Equal("Linked label", actual.Text);
        Assert.Equal("Aptos", actual.FontFamily);
        Assert.Equal(OfficeColor.Parse("FFFF00"), actual.BackgroundColor);
        Assert.Equal(OfficeColor.Parse("FFFFFF"), actual.Color);
        Assert.Equal("https://example.test/final-label", actual.Hyperlink?.AbsoluteUri);
        Assert.True(actual.HasMouseOverInteraction);
        Assert.True(actual.MouseOverStopsSound);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void CellAndTextBoxFormattingPreservesLinkedRuns(bool tableCell) {
        using var presentation = PowerPointDocument.Create();
        PowerPointSlide slide = presentation.AddSlide();
        PowerPointTableCell? cell = null;
        PowerPointTextBox? textBox = null;
        PowerPointTextRun run;
        if (tableCell) {
            cell = slide.AddTable(1, 1, new PowerPointTableOptions { Left = global::OfficeIMO.OfficeLength.Points(20), Top = global::OfficeIMO.OfficeLength.Points(20), Width = global::OfficeIMO.OfficeLength.Points(300), Height = global::OfficeIMO.OfficeLength.Points(80) }).GetCell(0, 0);
            cell.Text = "Linked label";
            run = cell.Runs.Single();
        } else {
            textBox = slide.AddTextBox("Linked label");
            run = textBox.Paragraphs.Single().Runs.Single();
        }
        run.Hyperlink("https://example.test/linked-label");
        run.MouseOverStopsSound(true);
        if (cell != null) {
            cell.FontFamily = "Aptos";
            cell.Color = OfficeColor.Parse("FFFFFF");
        } else {
            textBox!.FontFamily = "Aptos";
            textBox.Color = OfficeColor.Parse("FFFFFF");
        }

        using var stream = new MemoryStream();
        presentation.Save(stream);
        stream.Position = 0;
        using var reopened = PowerPointDocument.Load(stream);
        Assert.Empty(PowerPointPackageFixture.Validate(reopened));
        PowerPointSlide actualSlide = reopened.Slides.Single();
        PowerPointTextRun actual = tableCell
            ? actualSlide.Tables.Single().GetCell(0, 0).Runs.Single()
            : actualSlide.TextBoxes.Single().Paragraphs.Single().Runs.Single();
        Assert.Equal("Linked label", actual.Text);
        Assert.Equal("Aptos", actual.FontFamily);
        Assert.Equal(OfficeColor.Parse("FFFFFF"), actual.Color);
        Assert.Equal("https://example.test/linked-label", actual.Hyperlink?.AbsoluteUri);
        Assert.True(actual.MouseOverStopsSound);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ExplicitColorReplacesImportedFillWithoutChangingScriptFonts(bool gradient) {
        using var presentation = PowerPointDocument.Create();
        PowerPointTextRun run = presentation.AddSlide().AddTextBox("Imported label")
            .Paragraphs.Single().Runs.Single();
        run.Hyperlink("https://example.test/imported-label");
        run.EditFixtureRunProperties(properties => {
            properties.AddChild(new A.LatinFont { Typeface = "Aptos" }, true);
            properties.AddChild(new A.EastAsianFont { Typeface = "Noto Sans CJK JP" }, true);
            properties.AddChild(new A.ComplexScriptFont { Typeface = "Noto Sans Arabic" }, true);
            if (gradient) {
                properties.AddChild(new A.GradientFill(new A.GradientStopList(
                    new A.GradientStop(new A.RgbColorModelHex { Val = "123456" }) { Position = 0 },
                    new A.GradientStop(new A.RgbColorModelHex { Val = "654321" }) { Position = 100000 })), true);
            } else {
                properties.AddChild(new A.NoFill(), true);
            }
        });
        Assert.Empty(PowerPointPackageFixture.Validate(presentation));
        using var source = new MemoryStream();
        presentation.Save(source);
        source.Position = 0;
        using var imported = PowerPointDocument.Load(source);
        imported.Slides.Single().TextBoxes.Single().Paragraphs.Single().Runs.Single().Color = OfficeColor.Parse("FFFFFF");
        using var output = new MemoryStream();
        imported.Save(output);
        output.Position = 0;
        using var reopened = PowerPointDocument.Load(output);
        Assert.Empty(PowerPointPackageFixture.Validate(reopened));
        A.RunProperties actual = reopened.Slides.Single().TextBoxes.Single().Paragraphs.Single().Runs.Single()
            .ReadFixtureRunProperties()!;
        Assert.Equal("FFFFFF", actual.GetFirstChild<A.SolidFill>()?.RgbColorModelHex?.Val?.Value);
        Assert.Null(actual.GetFirstChild<A.GradientFill>());
        Assert.Null(actual.GetFirstChild<A.NoFill>());
        Assert.Equal("Aptos", actual.GetFirstChild<A.LatinFont>()?.Typeface?.Value);
        Assert.Equal("Noto Sans CJK JP", actual.GetFirstChild<A.EastAsianFont>()?.Typeface?.Value);
        Assert.Equal("Noto Sans Arabic", actual.GetFirstChild<A.ComplexScriptFont>()?.Typeface?.Value);
        Assert.Equal("https://example.test/imported-label", reopened.Slides.Single().TextBoxes.Single()
            .Paragraphs.Single().Runs.Single().Hyperlink?.AbsoluteUri);
    }
}
