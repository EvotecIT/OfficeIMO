using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using Xunit;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;

namespace OfficeIMO.Tests;

public partial class Word {
    // A body text box with no wrapping floats at its anchor position and leaves the body text where it is.
    // A box that stays in the flow moves the paragraphs anchoring the others, so then every body box stays there.
    // The flow also keeps a box placed from its column in a section with several columns, a box placed from a
    // line that text before it can move, and boxes that must not overlap a peer.
    [Theory]
    [InlineData("alone")]
    // A picture without wrapping in the same paragraph floats at its own position beside the box.
    [InlineData("pictureBeside")]
    [InlineData("wrappingPeer")]
    [InlineData("columnInColumns")]
    [InlineData("lineAfterText")]
    [InlineData("disallowedOverlapPeer")]
    public void SaveAsPdf_BodyTextBoxWithoutWrappingFloatsAtItsAnchor(string scenario) {
        using WordDocument document = WordDocument.Create();
        if (scenario == "columnInColumns") document.Sections[0].ColumnCount = 2;
        WordParagraph paragraph = document.AddParagraph("BODYTEXT");
        WordTextBox box = paragraph.AddText(string.Empty).AddTextBox("BOXTEXT", WordImageTextWrapping.InFrontOfText);
        box.HorizontalPositionRelativeFrom = scenario == "columnInColumns" ? WordHorizontalRelativePosition.Column : WordHorizontalRelativePosition.Page;
        box.VerticalPositionRelativeFrom = scenario == "lineAfterText" ? WordVerticalRelativePosition.Line : WordVerticalRelativePosition.Page;
        box.HorizontalPositionOffset = OfficeLength.Points(300D);
        box.VerticalPositionOffset = OfficeLength.Points(400D);
        if (scenario == "pictureBeside") {
            using var source = new MemoryStream(OfficeIMO.Drawing.OfficeRasterImageEncoder.Encode(
                new OfficeIMO.Drawing.OfficeRasterImage(4, 4, OfficeIMO.OfficeColor.Red), OfficeIMO.Drawing.OfficeImageExportFormat.Png));
            WordImage picture = paragraph.AddImage(source, "logo.png", OfficeLength.Points(40D), OfficeLength.Points(40D),
                options: new WordImageOptions { Wrapping = WordImageTextWrapping.InFrontOfText });
            picture.HorizontalPositionRelativeFrom = WordHorizontalRelativePosition.Page;
            picture.VerticalPositionRelativeFrom = WordVerticalRelativePosition.Page;
            picture.HorizontalPositionOffset = OfficeLength.Points(100D);
            picture.VerticalPositionOffset = OfficeLength.Points(500D);
        }
        document.AddParagraph("AFTER");
        // A fixed-size peer that wraps text; one that grows with its text keeps the bounded flow.
        if (scenario == "wrappingPeer")
            document.AddParagraph("PEER").AddText(string.Empty).AddTextBox("PEERBOX", WordImageTextWrapping.Square).AutoFit = WordTextBoxAutoFitType.NoAutoFit;
        if (scenario == "disallowedOverlapPeer") {
            document.AddParagraph("PEER").AddText(string.Empty).AddTextBox("PEERBOX", WordImageTextWrapping.InFrontOfText);
            box.AnchorNode().SetAttribute("allowOverlap", "0");
        }

        byte[] bytes = document.ToPdf().ToBytes();
        using PdfPigDocument pdf = PdfPigDocument.Open(bytes);
        var page = pdf.GetPage(1);
        double pageHeight = page.Height;
        if (scenario == "pictureBeside") {
            var placement = Assert.Single(OfficeIMO.Pdf.PdfDocument.Load(bytes).Images.Placements());
            Assert.Equal(100D, placement.X, 1);
            Assert.Equal(500D, pageHeight - placement.Y - placement.Height, 1);
        }
        var words = page.GetWords().ToList();
        var boxText = Assert.Single(words, word => word.Text == "BOXTEXT").BoundingBox;
        var body = Assert.Single(words, word => word.Text == "BODYTEXT").BoundingBox;
        var after = Assert.Single(words, word => word.Text == "AFTER").BoundingBox;
        // A peer box that wraps text floats as well, so only the remaining scenarios keep the box in the flow.
        if (scenario is not ("alone" or "pictureBeside" or "wrappingPeer")) {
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
    [Theory]
    [InlineData(20D)]
    // A stored height no taller than the box's insets still grows to its text.
    [InlineData(5D)]
    public void SaveAsPdf_BodyTextBoxThatFitsItsTextKeepsTheOverflowingLines(double storedHeight) {
        using WordDocument document = WordDocument.Create();
        WordParagraph paragraph = document.AddParagraph("BODYTEXT");
        WordTextBox box = paragraph.AddText(string.Empty).AddTextBox("LINE1", WordImageTextWrapping.InFrontOfText);
        box.RelativeWidthPercentage = 0;
        box.RelativeHeightPercentage = 0;
        box.Width = OfficeLength.Points(100D);
        box.Height = OfficeLength.Points(storedHeight);
        for (int line = 2; line <= 6; line++) box.Paragraphs[0].AddParagraph("LINE" + line);
        box.AutoFit = WordTextBoxAutoFitType.ResizeShapeToFitText;
        box.FillColor = OfficeIMO.OfficeColor.FromRgb(0, 200, 0);
        byte[] bytes = document.ToPdf().ToBytes();
        using PdfPigDocument pdf = PdfPigDocument.Open(bytes);
        var page = pdf.GetPage(1);
        // The last line is painted, not clipped at the stored 20pt height.
        var last = Assert.Single(page.GetWords(), word => word.Text == "LINE6").BoundingBox;
        // The fill grows with the text, so it still lies under and just below the last line.
        var rendered = OfficeIMO.Pdf.PdfDocument.Load(bytes).Render.Pages(new OfficeIMO.Pdf.PdfImageExportOptions { Scale = 72 / 96D, PageSelector = OfficeIMO.Pdf.PdfPageSelection.From(1).ToPageSelector() })[0];
        Assert.True(OfficeIMO.Drawing.OfficePngReader.TryDecode(rendered.Bytes!, out var bitmap));
        int x = (int)Math.Round(last.Left + 1D), y = (int)Math.Round(page.Height - last.Bottom + 2D);
        int index = (y * bitmap!.Width + x) * 4;
        byte[] pixels = bitmap.GetPixels();
        Assert.True(pixels[index] < 60 && pixels[index + 1] > 150 && pixels[index + 2] < 60,
            $"Expected the box fill below the last line, found {pixels[index]},{pixels[index + 1]},{pixels[index + 2]}.");
    }
}
