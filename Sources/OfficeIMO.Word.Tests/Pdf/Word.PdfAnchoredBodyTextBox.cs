using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using Xunit;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;

namespace OfficeIMO.Tests;

public partial class Word {
    // A body text box with no wrapping floats at its anchor position and leaves the body text where it is.
    // A box that stays in the flow moves the paragraphs anchoring the others, so then every body box stays there.
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void SaveAsPdf_BodyTextBoxWithoutWrappingFloatsAtItsAnchor(bool wrappingPeer) {
        using WordDocument document = WordDocument.Create();
        WordParagraph paragraph = document.AddParagraph("BODYTEXT");
        WordTextBox box = paragraph.AddText(string.Empty).AddTextBox("BOXTEXT", WordImageTextWrapping.InFrontOfText);
        box.HorizontalPositionRelativeFrom = WordHorizontalRelativePosition.Page;
        box.VerticalPositionRelativeFrom = WordVerticalRelativePosition.Page;
        box.HorizontalPositionOffset = OfficeLength.Points(300D);
        box.VerticalPositionOffset = OfficeLength.Points(400D);
        document.AddParagraph("AFTER");
        if (wrappingPeer) document.AddParagraph("PEER").AddText(string.Empty).AddTextBox("PEERBOX", WordImageTextWrapping.Square);

        using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf().ToBytes());
        var page = pdf.GetPage(1);
        double pageHeight = page.Height;
        var words = page.GetWords().ToList();
        var boxText = Assert.Single(words, word => word.Text == "BOXTEXT").BoundingBox;
        var body = Assert.Single(words, word => word.Text == "BODYTEXT").BoundingBox;
        var after = Assert.Single(words, word => word.Text == "AFTER").BoundingBox;
        if (wrappingPeer) {
            Assert.True(pageHeight - boxText.Top < 400D, "The box stays in the flow with its paragraph.");
            return;
        }
        // The box text starts inside the box, past its 7.2pt left inset.
        Assert.InRange(boxText.Left, 300D, 315D);
        Assert.InRange(pageHeight - boxText.Top, 400D, 420D);
        // The next paragraph follows the body text directly, with no room taken by the box.
        Assert.InRange(body.Bottom - after.Bottom, 5D, 30D);
    }

    // The document's first paragraph keeps its space before when it anchors a floating box.
    [Fact]
    public void SaveAsPdf_FirstParagraphAnchoringATextBoxKeepsItsSpaceBefore() {
        static double TitleTop(bool withBox) {
            using WordDocument document = WordDocument.Create();
            WordParagraph paragraph = document.AddParagraph("TITLE");
            paragraph.LineSpacingBefore = OfficeLength.Points(24D);
            if (withBox) {
                WordTextBox box = paragraph.AddText(string.Empty).AddTextBox("BOXTEXT", WordImageTextWrapping.InFrontOfText);
                box.HorizontalPositionRelativeFrom = WordHorizontalRelativePosition.Page;
                box.VerticalPositionRelativeFrom = WordVerticalRelativePosition.Page;
                box.HorizontalPositionOffset = OfficeLength.Points(300D);
                box.VerticalPositionOffset = OfficeLength.Points(400D);
            }
            using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf().ToBytes());
            return Assert.Single(pdf.GetPage(1).GetWords(), word => word.Text == "TITLE").BoundingBox.Top;
        }

        Assert.Equal(TitleTop(withBox: false), TitleTop(withBox: true), 2);
    }

    // A box that resizes to fit its text keeps every line, even past its stored height.
    [Fact]
    public void SaveAsPdf_BodyTextBoxThatFitsItsTextKeepsTheOverflowingLines() {
        using WordDocument document = WordDocument.Create();
        WordParagraph paragraph = document.AddParagraph("BODYTEXT");
        WordTextBox box = paragraph.AddText(string.Empty).AddTextBox("LINE1", WordImageTextWrapping.InFrontOfText);
        box.RelativeWidthPercentage = 0;
        box.RelativeHeightPercentage = 0;
        box.Width = OfficeLength.Points(100D);
        box.Height = OfficeLength.Points(20D);
        for (int line = 2; line <= 6; line++) box.Paragraphs[0].AddParagraph("LINE" + line);
        using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf().ToBytes());
        var page = pdf.GetPage(1);
        Assert.Contains(page.GetWords(), word => word.Text == "LINE6");
        // No clip rectangle stops above the last line.
        var operations = page.Operations;
        for (int index = 1; index < operations.Count; index++) {
            if (operations[index] is not UglyToad.PdfPig.Graphics.Operations.ClippingPaths.ModifyClippingByNonZeroWindingIntersect ||
                operations[index - 1] is not UglyToad.PdfPig.Graphics.Operations.PathConstruction.AppendRectangle clip) continue;
            Assert.False(clip.Height < 100D, $"A {clip.Height:0.#}pt clip cuts the text box's lines.");
        }
    }
}
