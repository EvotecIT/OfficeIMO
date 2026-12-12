using OfficeIMO.Excel;
using OfficeIMO.Excel.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Excel {
    [Fact]
    public void SaveAsPdf_WrappedAndShrunkCellsPreserveNeighborFontSizes() {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Layout");
        sheet.ColumnWidth(1, ExcelColumnWidth.Characters(12));
        sheet.ColumnWidth(2, ExcelColumnWidth.Characters(25));
        sheet.ColumnWidth(3, ExcelColumnWidth.Characters(15));
        sheet.RowHeight(1, ExcelColumnWidth.Length(OfficeIMO.OfficeLength.Points(45)));
        sheet.RowHeight(2, ExcelColumnWidth.Length(OfficeIMO.OfficeLength.Points(24)));
        sheet.Cell(1, 1).Value("Neighbor1");
        sheet.Cell(1, 2).Value("The quick brown fox jumps over the lazy dog with enough words to wrap.");
        sheet.Cell(1, 3).Value("Amount");
        sheet.Cell(1, 2).WrapText();
        sheet.Cell(2, 1).Value("Neighbor2");
        sheet.Cell(2, 2).Value("Normal");
        sheet.Cell(2, 3).Value("Shrink this long cell text");
        sheet.Cell(2, 3).ShrinkToFit();
        for (int row = 1; row <= 2; row++) {
            for (int column = 1; column <= 3; column++) {
                sheet.Cell(row, column).FontSize(global::OfficeIMO.OfficeLength.Points(11));
                sheet.Cell(row, column).FontFamily("Arial");
            }
        }
        using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf(new ExcelPdfExportOptions {
            HeaderRowCount = 0, IncludeSheetHeadings = false
        }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        var words = pdf.GetPage(1).GetWords().ToArray();
        foreach (string text in new[] { "Neighbor1", "Neighbor2", "Amount", "Normal", "quick", "wrap." }) {
            var word = Assert.Single(words, word => word.Text == text);
            Assert.All(word.Letters, letter => Assert.InRange(letter.PointSize, 10.99, 11.01));
        }
        var quick = Assert.Single(words, word => word.Text == "quick");
        var wrap = Assert.Single(words, word => word.Text == "wrap.");
        Assert.True(quick.BoundingBox.Bottom - wrap.BoundingBox.Bottom > 15);
        var shrunk = Assert.Single(words, word => word.Text == "Shrink");
        Assert.All(shrunk.Letters, letter => Assert.InRange(letter.PointSize, 4, 10));
    }
}
