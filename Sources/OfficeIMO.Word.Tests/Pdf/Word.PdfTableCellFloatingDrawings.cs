using OfficeIMO.Drawing;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using Xunit;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;

namespace OfficeIMO.Tests;

public partial class Word {
    // Word places a drawing anchored in a table cell from the cell's edge and its paragraph. In front of or behind the text
    // it takes no room; with square wrapping the text stands beside it and the row grows to hold it.
    [Theory]
    [InlineData(WordTextWrapping.InFrontOfText)]
    [InlineData(WordTextWrapping.Square)]
    public void SaveAsPdf_PictureAnchoredInATableCellFloatsAtItsParagraph(WordTextWrapping wrapping) {
        (UglyToad.PdfPig.Core.PdfRectangle Picture, UglyToad.PdfPig.Core.PdfRectangle First, UglyToad.PdfPig.Core.PdfRectangle Second,
            UglyToad.PdfPig.Core.PdfRectangle Below) Convert(bool picture) {
            using WordDocument document = WordDocument.Create();
            WordTable table = document.AddTable(2, 2);
            WordTableCell cell = table.Rows[0].Cells[1];
            cell.Paragraphs[0].Text = "FIRST";
            WordParagraph second = cell.AddParagraph("SECOND");
            table.Rows[1].Cells[1].Paragraphs[0].Text = "BELOW";
            if (picture) {
                using var source = new MemoryStream(OfficeRasterImageEncoder.Encode(new OfficeRasterImage(4, 4, OfficeColor.Red), OfficeImageExportFormat.Png));
                WordImage image = second.AddImage(source, OfficeLength.Points(40D), OfficeLength.Points(90D), new WordImageOptions { FileName = "cell.png", Wrapping = wrapping });
                image.HorizontalPositionRelativeFrom = WordHorizontalRelativePosition.Column;
                image.HorizontalPositionOffset = OfficeLength.Points(0D);
                image.VerticalPositionRelativeFrom = WordVerticalRelativePosition.Paragraph;
                image.VerticalPositionOffset = OfficeLength.Points(0D);
            }
            using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf().ToBytes());
            var page = pdf.GetPage(1);
            UglyToad.PdfPig.Core.PdfRectangle Word(string text) => Assert.Single(page.GetWords(), word => word.Text == text).BoundingBox;
            return (picture ? Assert.Single(page.GetImages()).BoundingBox : default, Word("FIRST"), Word("SECOND"), Word("BELOW"));
        }

        var plain = Convert(picture: false);
        var floated = Convert(picture: true);

        Assert.Equal(plain.First.Bottom, floated.First.Bottom, 1);
        Assert.Equal(plain.Second.Bottom, floated.Second.Bottom, 1);
        Assert.Equal(plain.First.Left, floated.Picture.Left, 0);
        Assert.InRange(floated.Picture.Top, floated.Second.Top, floated.First.Bottom);
        if (wrapping == WordTextWrapping.Square) {
            Assert.True(floated.Second.Left >= floated.Picture.Right);
            Assert.True(floated.Below.Top < floated.Picture.Bottom);
        } else {
            Assert.Equal(plain.Second.Left, floated.Second.Left, 1);
            Assert.Equal(plain.Below.Bottom, floated.Below.Bottom, 1);
        }
    }
}
