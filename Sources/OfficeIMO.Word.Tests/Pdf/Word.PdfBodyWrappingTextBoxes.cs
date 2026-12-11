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
        WordTextBox box = document.AddParagraph().AddTextBox("REFERENCE", WordImageTextWrapping.Square);
        box.HorizontalPositionRelativeFrom = WordHorizontalRelativePosition.Page;
        box.HorizontalPositionOffset = OfficeIMO.OfficeLength.Points(360);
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
}
