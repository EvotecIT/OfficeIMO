using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using Xunit;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;

namespace OfficeIMO.Tests;

public partial class Word {
    // A body text box with no wrapping floats at its anchor position and leaves the body text where it is.
    // A box that stays in the flow moves the paragraphs anchoring the others, so then every body box stays there.
    // A box placed from its column in a section with several columns stays in the flow, which knows the column.
    [Theory]
    [InlineData(false, false)]
    [InlineData(true, false)]
    [InlineData(false, true)]
    public void SaveAsPdf_BodyTextBoxWithoutWrappingFloatsAtItsAnchor(bool wrappingPeer, bool columnInColumns) {
        using WordDocument document = WordDocument.Create();
        if (columnInColumns) document.Sections[0].ColumnCount = 2;
        WordParagraph paragraph = document.AddParagraph("BODYTEXT");
        WordTextBox box = paragraph.AddText(string.Empty).AddTextBox("BOXTEXT", WordImageTextWrapping.InFrontOfText);
        box.HorizontalPositionRelativeFrom = columnInColumns ? WordHorizontalRelativePosition.Column : WordHorizontalRelativePosition.Page;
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
        if (wrappingPeer || columnInColumns) {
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
        box.AutoFit = WordTextBoxAutoFitType.ResizeShapeToFitText;
        box.FillColor = OfficeIMO.OfficeColor.FromRgb(0, 200, 0);
        byte[] bytes = document.ToPdf().ToBytes();
        using PdfPigDocument pdf = PdfPigDocument.Open(bytes);
        var page = pdf.GetPage(1);
        // The last line is painted, not clipped at the stored 20pt height.
        var last = Assert.Single(page.GetWords(), word => word.Text == "LINE6").BoundingBox;
        // The fill grows with the text, so it still lies under and just below the last line.
        var rendered = OfficeIMO.Pdf.PdfDocument.Load(bytes).Render.Pages(OfficeIMO.Pdf.PdfPageSelection.From(1),
            new OfficeIMO.Pdf.PdfPageRenderOptions { Dpi = 72 })[0];
        Assert.True(OfficeIMO.Drawing.OfficePngReader.TryDecode(rendered.Bytes!, out var bitmap));
        int x = (int)Math.Round(last.Left + 1D), y = (int)Math.Round(page.Height - last.Bottom + 2D);
        int index = (y * bitmap!.Width + x) * 4;
        byte[] pixels = bitmap.GetPixels();
        Assert.True(pixels[index] < 60 && pixels[index + 1] > 150 && pixels[index + 2] < 60,
            $"Expected the box fill below the last line, found {pixels[index]},{pixels[index + 1]},{pixels[index + 2]}.");
    }
}
