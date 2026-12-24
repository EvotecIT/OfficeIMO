using OfficeIMO.Drawing;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using Xunit;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;

namespace OfficeIMO.Tests;

public partial class Word {
    // Drawings placed from the paragraph are measured from above its space before; ones placed from the line are not.
    [Theory]
    [InlineData(WordVerticalRelativePosition.Paragraph, false, 30D)]
    [InlineData(WordVerticalRelativePosition.Line, false, 0D)]
    // The space before a document's first paragraph is laid out separately and counts the same way.
    [InlineData(WordVerticalRelativePosition.Paragraph, true, 30D)]
    public void SaveAsPdf_ParagraphAnchorStartsAboveTheSpaceBefore(WordVerticalRelativePosition reference, bool first, double expected) {
        double Top(double spaceBefore) {
            using WordDocument document = WordDocument.Create();
            if (!first) document.AddParagraph("BEFORE").SpacingAfter = OfficeLength.Points(0D);
            WordParagraph paragraph = document.AddParagraph("ANCHOR");
            paragraph.SpacingBefore = OfficeLength.Points(spaceBefore);
            using var source = new MemoryStream(OfficeRasterImageEncoder.Encode(new OfficeRasterImage(4, 4, OfficeColor.Red), OfficeImageExportFormat.Png));
            WordImage picture = paragraph.AddImage(source, OfficeLength.Points(40D), OfficeLength.Points(40D), new WordImageOptions { FileName = "anchor.png", Wrapping = WordTextWrapping.InFrontOfText });
            picture.HorizontalPositionRelativeFrom = WordHorizontalRelativePosition.Page;
            picture.HorizontalPositionOffset = OfficeLength.Points(300D);
            picture.VerticalPositionRelativeFrom = reference;
            picture.VerticalPositionOffset = OfficeLength.Points(0D);
            byte[] bytes = document.ToPdf().ToBytes();
            var placement = Assert.Single(OfficeIMO.Pdf.PdfDocument.Load(bytes).Images.GetPlacements());
            using PdfPigDocument pdf = PdfPigDocument.Open(bytes);
            double text = Assert.Single(pdf.GetPage(1).GetWords(), word => word.Text == "ANCHOR").BoundingBox.Bottom;
            // How far the picture's top lies above the paragraph's text.
            return placement.Y + placement.Height - text;
        }

        Assert.Equal(expected, Top(30D) - Top(0D), 1);
    }
}
