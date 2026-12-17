using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public class PdfParagraphAuthoringTests {
    [Fact]
    public void LinksInheritFormattingAndEnablingAnExistingDecorationKeepsItsPattern() {
        using var document = PdfDocument.Create();
        var paragraph = document.AddParagraph();
        paragraph.RunDefaults.Bold = true;
        paragraph.RunDefaults.Italic = true;
        paragraph.RunDefaults.UnderlineStyle = OfficeTextDecorationStyle.Wavy;
        paragraph.RunDefaults.StrikethroughStyle = OfficeTextDecorationStyle.Double;
        var link = paragraph.AddLink("Visit", "https://example.org/");
        var bookmark = paragraph.AddBookmarkLink("Section", "section");
        foreach (var run in new[] { link, bookmark }) {
            Assert.True(run.Bold);
            Assert.True(run.Italic);
            run.Underline(value: true).Strikethrough(value: true);
            Assert.Equal(OfficeTextDecorationStyle.Wavy, run.UnderlineStyle);
            Assert.Equal(OfficeTextDecorationStyle.Double, run.StrikethroughStyle);
        }

        link.Bold(value: false).Italic(value: false).Underline(false).Strikethrough(false);
        Assert.False(link.Bold);
        Assert.False(link.Italic);
        Assert.False(link.Underline);
        Assert.False(link.Strikethrough);
        link.UnderlineStyle(value: OfficeTextDecorationStyle.Dashed).StrikethroughStyle(value: OfficeTextDecorationStyle.Double);
        Assert.Equal(OfficeTextDecorationStyle.Dashed, link.UnderlineStyle);
        Assert.Equal(OfficeTextDecorationStyle.Double, link.StrikethroughStyle);
    }

    [Fact]
    public void ParagraphRejectsNullRunsDuringAuthoring() {
        using var document = PdfDocument.Create();
        var paragraph = document.AddParagraph("Existing");
        Assert.Throws<ArgumentException>(() => paragraph.AddRuns(new PdfTextRun[] { null! }));
        Assert.Equal("Existing", Assert.Single(paragraph.Runs).Text);
    }

    [Fact]
    public void AddText_SetBoldFormatsOnlyThatRun_AndRunDefaultsApplyToLaterRuns() {
        var document = PdfDocument.Create();
        PdfParagraph paragraph = document.AddParagraph();
        paragraph.AddText("BoldRun ").Bold();
        paragraph.AddText("PlainRun ");
        paragraph.RunDefaults.Italic = true;
        paragraph.AddText("ItalicRun");

        var spans = PdfReadDocument.Open(document.ToBytes()).Pages.SelectMany(page => page.GetTextSpans()).ToArray();

        var bold = Assert.Single(spans, span => span.Text.Contains("BoldRun"));
        Assert.True(bold.IsBold);
        Assert.False(bold.IsItalic);
        var plain = Assert.Single(spans, span => span.Text.Contains("PlainRun"));
        Assert.False(plain.IsBold);
        Assert.False(plain.IsItalic);
        var italic = Assert.Single(spans, span => span.Text.Contains("ItalicRun"));
        Assert.True(italic.IsItalic);
        Assert.False(italic.IsBold);
    }

    [Fact]
    public void AddParagraph_ReturnsLiveParagraph_WhoseLaterEditsAreRendered() {
        var document = PdfDocument.Create();
        PdfParagraph paragraph = document.AddParagraph("FirstRun ");
        document.AddParagraph("NextParagraph");
        paragraph.AddText("LateRun").Bold();
        paragraph.Runs[0].Italic();

        var spans = PdfReadDocument.Open(document.ToBytes()).Pages.SelectMany(page => page.GetTextSpans()).ToArray();

        Assert.True(Assert.Single(spans, span => span.Text.Contains("FirstRun")).IsItalic);
        var late = Assert.Single(spans, span => span.Text.Contains("LateRun"));
        Assert.True(late.IsBold);
        Assert.True(late.Y > Assert.Single(spans, span => span.Text.Contains("NextParagraph")).Y);
    }
}
