using OfficeIMO.Drawing;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using Xunit;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;

namespace OfficeIMO.Tests;

public partial class Word {
    // An empty line stands beside a picture when the column has a quarter of an inch free there. The paragraph's indents
    // do not count against that room, so empty indented paragraphs stay beside a centered picture.
    [Theory]
    [InlineData(90D, true)]
    [InlineData(50D, true)]
    [InlineData(15D, false)]
    public void SaveAsPdf_EmptyIndentedParagraphsStayBesideAPictureWithRoomInTheColumn(double free, bool beside) {
        double Text(bool picture) {
            using WordDocument document = WordDocument.Create();
            double column = document.Sections[0].PageSetup.Size.Width!.Value.ToPoints() - 144D;
            document.Sections[0].PageSetup.Margins.Left = document.Sections[0].PageSetup.Margins.Right = OfficeLength.Points(72D);
            WordParagraph anchor = document.AddParagraph();
            anchor.IndentStart = OfficeLength.Points(36D);
            anchor.IndentEnd = OfficeLength.Points(36D);
            if (picture) {
                using var source = new MemoryStream(OfficeRasterImageEncoder.Encode(new OfficeRasterImage(4, 4, OfficeColor.Red), OfficeImageExportFormat.Png));
                WordImage image = anchor.AddImage(source, OfficeLength.Points(column - 2D * free), OfficeLength.Points(60D), new WordImageOptions { FileName = "wide.png", Wrapping = WordTextWrapping.Square });
                image.HorizontalPositionRelativeFrom = WordHorizontalRelativePosition.Page;
                image.HorizontalPositionOffset = OfficeLength.Points(72D + free);
                image.VerticalPositionRelativeFrom = WordVerticalRelativePosition.Paragraph;
                image.VerticalPositionOffset = OfficeLength.Points(0D);
            }
            for (int index = 0; index < 8; index++) {
                WordParagraph empty = document.AddParagraph();
                empty.IndentStart = OfficeLength.Points(36D);
                empty.IndentEnd = OfficeLength.Points(36D);
            }
            document.AddParagraph("AFTER");
            using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf().ToBytes());
            return Assert.Single(pdf.GetPage(1).GetWords(), word => word.Text == "AFTER").BoundingBox.Bottom;
        }

        double moved = Text(picture: false) - Text(picture: true);
        if (beside) Assert.Equal(0D, moved, 1);
        else Assert.InRange(moved, 20D, 80D);
    }
}
