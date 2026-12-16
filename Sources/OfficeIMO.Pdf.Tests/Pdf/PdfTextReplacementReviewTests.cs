using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public sealed class PdfTextReplacementReviewTests {
    [Theory]
    [InlineData(30)] [InlineData(45)] [InlineData(60)] [InlineData(135)] [InlineData(225)]
    public void DiagonalMatchFitsItsBaselineAdvanceRatherThanEnclosingRectangle(double rotation) {
        byte[] bytes = PdfStamper.StampText(Create("Unchanged").ToBytes(), "AAAA", new PdfTextStampOptions {
            X = global::OfficeIMO.OfficeLength.Points(200), Y = global::OfficeIMO.OfficeLength.Points(300), Font = PdfStandardFont.Courier, FontSize = global::OfficeIMO.OfficeLength.Points(12), RotationDegrees = rotation
        });
        PdfDocument source = PdfDocument.Load(bytes);
        PdfTextMatch match = Assert.Single(source.TextEditor.Find("AAAA"));
        Assert.Throws<NotSupportedException>(() => source.TextEditor.Replace(match, "AAAAA",
            new PdfTextEditOptions { RegionWidthPolicy = PdfTextRegionWidthPolicy.RejectOverflow }));
        PdfTextEditResult result = source.TextEditor.Replace(match, "AAAAA", new PdfTextEditOptions {
            RegionWidthPolicy = PdfTextRegionWidthPolicy.ShrinkToFit, MinFontSize = 1
        });
        PdfTextMatch changed = Assert.Single(result.Document.TextEditor.Find("AAAAA"));
        Assert.InRange(changed.FontSize, 9.58, 9.62);
        Assert.Contains("Unchanged", result.Document.Read().Text);
    }

    [Fact]
    public void ClickingTextSelectsItsWordWithoutAdjacentWhitespaceOrWords() {
        PdfDocument source = Create("Before Account After");
        PdfTextMatch match = Assert.Single(source.TextEditor.Find("Account"));
        PdfPageInteractionMap map = source.Render.Interactions(1);
        var word = map.SelectWord((match.VisualBounds.TopLeft.X + match.VisualBounds.BottomRight.X) / 2,
            (match.VisualBounds.TopLeft.Y + match.VisualBounds.BottomRight.Y) / 2);
        Assert.Equal("Account", string.Concat(word.Select(region => region.Text)));
        Assert.Empty(map.SelectWord(1, 1));
        var spaces = map.TextRegions.Where(region => !string.IsNullOrEmpty(region.Text) && region.Text.All(char.IsWhiteSpace)).ToArray();
        Assert.NotEmpty(spaces);
        foreach (var space in spaces) {
            Assert.Empty(map.SelectWord((space.Quad.TopLeft.X + space.Quad.BottomRight.X) / 2,
                (space.Quad.TopLeft.Y + space.Quad.BottomRight.Y) / 2));
            Assert.Empty(map.SelectWord((space.Quad.TopLeft.X + space.Quad.BottomRight.X) / 2,
                (space.Quad.TopLeft.Y + space.Quad.BottomRight.Y) / 2, tolerance: 2));
        }
    }

    [Fact]
    public void SelectedOccurrencesShareOneRewriteAndPreserveUnselectedText() {
        PdfDocument source = Create("Account alpha Account beta Account gamma");
        PdfTextEditResult result = source.TextEditor.ReplaceSelected("Account", "Record", new[] { 0, 2 });
        Assert.Equal(2, result.AffectedCount);
        Assert.Equal(2, result.Document.TextEditor.Find("Record").Count);
        Assert.Single(result.Document.TextEditor.Find("Account"));
        Assert.Contains("beta", result.Document.Read().Text);
        Assert.Same(source, result.Document);
        Assert.Throws<ArgumentException>(() => source.TextEditor.ReplaceSelected("Account", "Record", new[] { 0, 0 }));
        Assert.Throws<ArgumentOutOfRangeException>(() => source.TextEditor.ReplaceSelected("Account", "Record", new[] { 3 }));
    }

    [Fact]
    public void MatchFitPolicyRejectsOverflowOrShrinksOnlyReplacement() {
        PdfDocument source = Create("Before Account After");
        PdfTextMatch match = Assert.Single(source.TextEditor.Find("Account"));
        const string replacement = "Longer account";
        Assert.Throws<NotSupportedException>(() => source.TextEditor.Replace(match, replacement,
            new PdfTextEditOptions { RegionWidthPolicy = PdfTextRegionWidthPolicy.RejectOverflow }));
        PdfTextEditResult result = source.TextEditor.Replace(match, replacement, new PdfTextEditOptions {
            RegionWidthPolicy = PdfTextRegionWidthPolicy.ShrinkToFit, MinFontSize = 1
        });
        PdfTextMatch changed = Assert.Single(result.Document.TextEditor.Find(replacement));
        Assert.True(changed.FontSize < match.FontSize);
        Assert.True(changed.Width <= match.Width + 0.1);
        Assert.Equal(Assert.Single(source.TextEditor.Find("Before")).FontSize,
            Assert.Single(result.Document.TextEditor.Find("Before")).FontSize, precision: 3);
        Assert.Equal(Assert.Single(source.TextEditor.Find("After")).FontSize,
            Assert.Single(result.Document.TextEditor.Find("After")).FontSize, precision: 3);
        Assert.NotEmpty(result.Warnings);
    }

    private static PdfDocument Create(string text) => PdfDocument.Create(compose =>
        compose.Page(page => page.Content(content => content.Item(item => item.Paragraph(paragraph => paragraph.AddText(text))))));
}
