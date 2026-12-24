using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using W = DocumentFormat.OpenXml.Wordprocessing;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Word {
    // A text box that resizes to its text and doesn't wrap it takes the width of its line, around the side it is aligned by.
    [Theory]
    [InlineData("center", 306D)]
    [InlineData("right", 612D)]
    [InlineData("left", 0D)]
    public void SaveAsPdf_UnwrappedTextBoxKeepsItsLineWhole(string alignment, double edge) {
        using WordDocument document = WordDocument.Create();
        document.PageSetup.Footer.AddParagraph().Edit(p => p.Append(new W.Run(RunningGroupDrawing(0, 700, 35, 35, "<wp:wrapNone/>",
            RunningTextBox("CLASSIFICATION", "<wps:bodyPr wrap=\"none\" lIns=\"0\" tIns=\"0\" rIns=\"0\" bIns=\"0\"><a:spAutoFit/></wps:bodyPr>"),
            group: false, horizontal: "<wp:align>" + alignment + "</wp:align>"))));
        document.AddParagraph("BODY");

        using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }));
        var word = Assert.Single(pdf.GetPage(1).GetWords(), item => item.Text == "CLASSIFICATION");
        double left = word.Letters[0].StartBaseLine.X, right = word.Letters[word.Letters.Count - 1].EndBaseLine.X;
        Assert.True(right - left > 60D);
        Assert.InRange(alignment == "center" ? (left + right) / 2D : alignment == "right" ? right : left, edge - 0.6D, edge + 0.6D);
    }
}
