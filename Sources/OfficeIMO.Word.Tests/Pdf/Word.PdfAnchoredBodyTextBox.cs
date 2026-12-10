using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using Xunit;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;

namespace OfficeIMO.Tests;

public partial class Word {
    // A body text box with no wrapping floats at its anchor position and leaves the body text where it is.
    [Fact]
    public void SaveAsPdf_BodyTextBoxWithoutWrappingFloatsAtItsAnchor() {
        using WordDocument document = WordDocument.Create();
        WordParagraph paragraph = document.AddParagraph("BODYTEXT");
        WordTextBox box = paragraph.AddText(string.Empty).AddTextBox("BOXTEXT", WordImageTextWrapping.InFrontOfText);
        box.HorizontalPositionRelativeFrom = WordHorizontalRelativePosition.Page;
        box.VerticalPositionRelativeFrom = WordVerticalRelativePosition.Page;
        box.HorizontalPositionOffset = OfficeLength.Points(300D);
        box.VerticalPositionOffset = OfficeLength.Points(400D);
        document.AddParagraph("AFTER");

        using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf().ToBytes());
        var page = pdf.GetPage(1);
        double pageHeight = page.Height;
        var words = page.GetWords().ToList();
        var boxText = Assert.Single(words, word => word.Text == "BOXTEXT").BoundingBox;
        var body = Assert.Single(words, word => word.Text == "BODYTEXT").BoundingBox;
        var after = Assert.Single(words, word => word.Text == "AFTER").BoundingBox;
        // The box text starts inside the box, past its 7.2pt left inset.
        Assert.InRange(boxText.Left, 300D, 315D);
        Assert.InRange(pageHeight - boxText.Top, 400D, 420D);
        // The next paragraph follows the body text directly, with no room taken by the box.
        Assert.InRange(body.Bottom - after.Bottom, 5D, 30D);
    }
}
