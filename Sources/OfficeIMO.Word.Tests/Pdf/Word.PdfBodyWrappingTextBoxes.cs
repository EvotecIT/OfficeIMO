using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using Xunit;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;

namespace OfficeIMO.Tests;

public partial class Word {
    // A body text box that wraps text around it, such as the reference block of a letter, sits at its own
    // position beside the text instead of taking a place in the flow.
    [Fact]
    public void SaveAsPdf_BodyTextBoxWithSquareWrappingKeepsItsPosition() {
        using WordDocument document = WordDocument.Create();
        document.AddParagraph("INTRO");
        WordTextBox box = document.AddParagraph().AddTextBox("REFERENCE", new WordTextBoxOptions { Wrapping = WordTextWrapping.Square });
        box.HorizontalPositionRelativeFrom = WordHorizontalRelativePosition.Page;
        box.HorizontalPositionOffset = OfficeIMO.OfficeLength.Points(360);
        box.AutoFit = WordTextBoxAutoFitType.NoAutoFit;
        document.AddParagraph("BODY");

        using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false }).ToBytes());
        var words = pdf.GetPage(1).GetWords().ToList();
        var reference = Assert.Single(words, word => word.Text == "REFERENCE").BoundingBox;
        var intro = Assert.Single(words, word => word.Text == "INTRO").BoundingBox;
        var body = Assert.Single(words, word => word.Text == "BODY").BoundingBox;
        Assert.InRange(reference.Left, 360D, 380D);
        Assert.Equal(72D, body.Left, 1);
        // The box takes no room in the flow: only the empty anchor paragraph lies between the two lines.
        Assert.InRange(intro.Bottom - body.Bottom, 30D, 60D);
    }

    // Word stores the height a growing box was last fitted to, so the box floats like one of a fixed size.
    [Fact]
    public void SaveAsPdf_FittedWrappingTextBoxKeepsItsPosition() {
        using WordDocument document = WordDocument.Create();
        document.AddParagraph("INTRO");
        WordTextBox box = document.AddParagraph().AddTextBox("REFERENCE", new WordTextBoxOptions { Wrapping = WordTextWrapping.Square });
        box.RelativeWidthPercentage = 0;
        box.RelativeHeightPercentage = 0;
        box.Width = OfficeIMO.OfficeLength.Points(120);
        box.Height = OfficeIMO.OfficeLength.Points(24);
        box.HorizontalPositionRelativeFrom = WordHorizontalRelativePosition.Page;
        box.HorizontalPositionOffset = OfficeIMO.OfficeLength.Points(360);
        box.AutoFit = WordTextBoxAutoFitType.ResizeShapeToFitText;
        document.AddParagraph("BODY");

        using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false }).ToBytes());
        var words = pdf.GetPage(1).GetWords().ToList();
        Assert.InRange(Assert.Single(words, word => word.Text == "REFERENCE").BoundingBox.Left, 360D, 380D);
        double intro = Assert.Single(words, word => word.Text == "INTRO").BoundingBox.Bottom, body = Assert.Single(words, word => word.Text == "BODY").BoundingBox.Bottom;
        Assert.InRange(intro - body, 30D, 60D);
    }

    // A wrapping box that grows to fit its text keeps body text out of all of that text, not just its stored height.
    [Fact]
    public void SaveAsPdf_GrowingWrappingTextBoxKeepsBodyTextOutOfItsText() {
        using WordDocument document = WordDocument.Create();
        WordTextBox box = document.AddParagraph().AddTextBox("BOX1", new WordTextBoxOptions { Wrapping = WordTextWrapping.Square });
        box.RelativeWidthPercentage = 0;
        box.RelativeHeightPercentage = 0;
        box.Width = OfficeIMO.OfficeLength.Points(200);
        box.AutoFit = WordTextBoxAutoFitType.ResizeShapeToFitText;
        box.Height = OfficeIMO.OfficeLength.Points(20);
        WordParagraph inner = box.Paragraphs[0];
        for (int line = 2; line <= 6; line++) inner.AddBreak().AddText("BOX" + line);
        document.AddParagraph(string.Join(" ", System.Linq.Enumerable.Range(0, 120).Select(i => "body" + i)));

        using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false }).ToBytes());
        var words = pdf.GetPage(1).GetWords().ToList();
        var boxLines = words.Where(word => word.Text.StartsWith("BOX", System.StringComparison.Ordinal)).Select(word => word.BoundingBox).ToList();
        Assert.Equal(6, boxLines.Count);
        foreach (var body in words.Where(word => word.Text.StartsWith("body", System.StringComparison.Ordinal)).Select(word => word.BoundingBox))
            Assert.DoesNotContain(boxLines, line => body.Left < line.Right && line.Left < body.Right && body.Bottom < line.Top && line.Bottom < body.Top);
    }
}
