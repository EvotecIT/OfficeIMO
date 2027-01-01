using OfficeIMO.Pdf;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using W = DocumentFormat.OpenXml.Wordprocessing;
using Xunit;

namespace OfficeIMO.Tests;

public partial class WordPdfPageFootnoteTests {
    [Theory]
    [InlineData("dashLong", false)]
    [InlineData("dotDash", false)]
    [InlineData("dashLong", true)]
    public void SaveAsPdf_UnqualifiedSeparatorDecorationReportsLossWhileRetainingTheRule(string pattern, bool inherited) {
        using WordDocument document = LoadFootnoteStorySelectionFixture();
        SetFootnoteStorySelectionMode(document, "15");
        var underline = new W.Underline { Val = pattern == "dashLong" ? W.UnderlineValues.DashLong : W.UnderlineValues.DotDash };
        if (inherited) WordPartXml.EditStyles(document, styles => styles.Append(new W.Style(new W.StyleName { Val = "Separator Line" }, new W.StyleRunProperties(underline)) {
            Type = W.StyleValues.Character, StyleId = "SeparatorLine", CustomStyle = true
        }));
        WordPartXml.EditFootnotes(document, footnotes => {
            var run = (W.Run)footnotes.Descendants<W.SeparatorMark>().Single().Parent!;
            run.RunProperties ??= new W.RunProperties();
            if (inherited) run.RunProperties.RunStyle = new W.RunStyle { Val = "SeparatorLine" };
            else run.RunProperties.Underline = underline;
        });
        Assert.Empty(document.ValidateDocument());
        string[] before = FootnoteStorySnapshot(document);

        PdfDocumentConversionResult result = document.ConvertToPdfWithEvidence(new WordPdfExportOptions { IncludePageNumbers = false });
        byte[] actual = result.ToBytes();
        PdfConversionWarning warning = Assert.Single(result.Warnings,
            item => item.Code == "native-footnote-separator-decoration-omitted");
        Assert.Equal("footnote separator", warning.Source);
        Assert.Equal(OfficeConversionLossKind.Omission, warning.LossKind);
        Assert.True(result.HasLoss);
        Assert.ThrowsAny<OfficeConversionException>(() => result.ThrowIfLoss());
        Assert.DoesNotContain(result.Warnings, item => item.Code is "native-footnote-separator-mark-omitted" or
            "native-footnote-placement-approximated");
        using var pdf = PdfPigDocument.Open(actual);
        AssertFootnoteStorySelectionInventory(pdf);
        foreach (var page in pdf.GetPages()) {
            var story = PageFootnoteToken(page, "START SEPARATOR");
            Assert.Contains(page.Paths, path => path.IsFilled && path.GetBoundingRectangle() is { } band &&
                Math.Abs(band.Width - 144D) < .001D && band.Height > 0D && band.Height < 2D &&
                band.Left >= story[story.Length - 1].EndBaseLine.X &&
                band.Left < story[story.Length - 1].EndBaseLine.X + story[0].PointSize &&
                band.Bottom > story[0].StartBaseLine.Y && band.Top < story[0].BoundingBox.Top);
        }
        Assert.Equal(before, FootnoteStorySnapshot(document));
        Assert.Empty(document.ValidateDocument());
    }

    [Theory]
    [InlineData("double", 3)]
    [InlineData("thick", 2)]
    [InlineData("strike", 2)]
    public void SaveAsPdf_SeparatorDecorationsAreDrawnAsBands(string decoration, int expected) {
        using WordDocument document = LoadFootnoteStorySelectionFixture();
        SetFootnoteStorySelectionMode(document, "15");
        WordPartXml.EditFootnotes(document, footnotes => {
            var run = (W.Run)footnotes.Descendants<W.SeparatorMark>().Single().Parent!;
            run.RunProperties ??= new W.RunProperties();
            if (decoration == "strike") run.RunProperties.DoubleStrike = new W.DoubleStrike();
            else run.RunProperties.Underline = new W.Underline { Val = decoration == "double" ? W.UnderlineValues.Double : W.UnderlineValues.Thick };
        });

        PdfDocumentConversionResult result = document.ConvertToPdfWithEvidence(new WordPdfExportOptions { IncludePageNumbers = false });
        Assert.DoesNotContain(result.Warnings, item => item.Code == "native-footnote-separator-decoration-omitted");
        using var pdf = PdfPigDocument.Open(result.ToBytes());
        var bands = pdf.GetPage(1).Paths.Where(path => path.IsFilled).Select(path => path.GetBoundingRectangle())
            .OfType<UglyToad.PdfPig.Core.PdfRectangle>().Where(band => Math.Abs(band.Width - 144D) < .001D && band.Height < 2D)
            .OrderByDescending(band => band.Bottom).ToArray();
        Assert.Equal(expected, bands.Length);
        for (int index = 1; index < bands.Length; index++) Assert.True(bands[index].Top < bands[index - 1].Bottom);
        if (decoration == "thick") Assert.True(bands[1].Height > 1.5D * bands[0].Height);
    }

    [Theory]
    [InlineData("dotted")]
    [InlineData("dash")]
    [InlineData("wave")]
    public void SaveAsPdf_ASeparatorPatternIsDrawnOnceBelowTheRule(string pattern) {
        using WordDocument document = LoadFootnoteStorySelectionFixture();
        SetFootnoteStorySelectionMode(document, "15");
        WordPartXml.EditFootnotes(document, footnotes => {
            var run = (W.Run)footnotes.Descendants<W.SeparatorMark>().Single().Parent!;
            run.RunProperties ??= new W.RunProperties();
            run.RunProperties.Underline = new W.Underline {
                Val = pattern == "dotted" ? W.UnderlineValues.Dotted : pattern == "dash" ? W.UnderlineValues.Dash : W.UnderlineValues.Wave
            };
        });

        PdfDocumentConversionResult result = document.ConvertToPdfWithEvidence(new WordPdfExportOptions { IncludePageNumbers = false });
        Assert.DoesNotContain(result.Warnings, item => item.Code == "native-footnote-separator-decoration-omitted");
        using var pdf = PdfPigDocument.Open(result.ToBytes());
        var paths = pdf.GetPage(1).Paths.Select(path => (path.IsStroked, Box: path.GetBoundingRectangle()))
            .Where(path => path.Box is { } box && Math.Abs(box.Width - 144D) < .01D && box.Height < 2D).ToArray();
        var rule = Assert.Single(paths, path => !path.IsStroked).Box!.Value;
        var line = Assert.Single(paths, path => path.IsStroked).Box!.Value;
        Assert.True(line.Top < rule.Bottom);
        Assert.Equal(pattern == "wave", line.Height > .1D);
    }
}
