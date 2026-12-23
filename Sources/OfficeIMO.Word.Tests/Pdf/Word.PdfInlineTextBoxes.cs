using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using Xunit;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;

namespace OfficeIMO.Tests;

public partial class Word {
    // A text box in line with the document's first text stands below the space before its paragraph, even when it is as
    // tall as the page's text area and so runs past the bottom margin.
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void SaveAsPdf_InlineTextBoxStandsBelowTheOpeningSpace(bool fillsPage) {
        double Top(double before) {
            using WordDocument document = WordDocument.Create();
            WordPageSetup page = document.Sections[0].PageSetup;
            double height = fillsPage ? page.Size.Height!.Value.ToPoints() - page.Margins.Top!.Value.ToPoints() - page.Margins.Bottom!.Value.ToPoints() : 80D;
            WordParagraph paragraph = document.AddParagraph(string.Empty);
            paragraph.SpacingBefore = OfficeLength.Points(before);
            WordTextBox box = paragraph.AddTextBox("BOXED", new WordTextBoxOptions { Wrapping = WordTextWrapping.InLineWithText });
            box.Width = OfficeLength.Points(200D);
            box.Height = OfficeLength.Points(height);
            using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf().ToBytes());
            return Assert.Single(pdf.GetPage(1).GetWords(), word => word.Text == "BOXED").BoundingBox.Top;
        }

        Assert.Equal(18D, Top(0D) - Top(18D), 1);
    }
}
