using OfficeIMO.Excel;
using OfficeIMO.Excel.Pdf;
using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

/// <summary>Compares a worksheet page with the PDF that Excel exported from the same workbook.</summary>
public sealed class ExcelOfficeReferencePdfTests {
    [Fact]
    public void HeaderPictureCodeBeforeTextPlacesThePictureFirst() {
        string folder = Path.Combine(RepositoryTestPaths.Find(), "Sources", "OfficeIMO.Pdf.Tests", "Pdf", "ReferenceBaselines");
        using ExcelDocument workbook = ExcelDocument.Load(Path.Combine(folder, "native-excel-daily-workbook.xlsx"));
        using var actual = UglyToad.PdfPig.PdfDocument.Open(workbook.ToPdf().ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }));
        using var expected = UglyToad.PdfPig.PdfDocument.Open(Path.Combine(folder, "microsoft-excel-16.109-native-excel-daily-workbook.pdf"));

        foreach (var page in new[] { expected.GetPage(1), actual.GetPage(1) }) {
            var picture = page.GetImages().OrderByDescending(image => image.BoundingBox.Top).First().BoundingBox;
            double text = page.GetWords().Where(word => word.Text == "Daily").OrderByDescending(word => word.BoundingBox.Top).First().Letters[0].StartBaseLine.X;
            Assert.InRange(text - picture.Right, -1.5D, 1.5D);
        }
    }

    [Fact]
    public void OutermostCellBordersAreNotCutByThePageClip() {
        using ExcelDocument workbook = ExcelDocument.Create();
        ExcelSheet sheet = workbook.AddSheet("Edges");
        sheet.Cell(1, 1).Value("Boxed");
        sheet.CellBorder(1, 1, OfficeIMO.Excel.ExcelBorderStyle.Thick);
        OfficeIMO.Pdf.PdfDocument pdf = workbook.ToPdf();

        using var raw = UglyToad.PdfPig.PdfDocument.Open(pdf.ToBytes());
        var page = raw.GetPage(1);
        var clips = page.Paths.Where(path => path.IsClipping).Select(path => path.GetBoundingRectangle()!.Value).ToArray();
        var strokes = page.Paths.Where(path => path.IsStroked).ToArray();
        Assert.NotEmpty(strokes);
        var outer = clips.OrderByDescending(clip => clip.Width * clip.Height).First();
        foreach (var stroke in strokes) {
            var bounds = stroke.GetBoundingRectangle()!.Value;
            double half = (double)stroke.LineWidth / 2D;
            Assert.True(bounds.Left - half >= outer.Left - 0.01D && bounds.Right + half <= outer.Right + 0.01D
                && bounds.Bottom - half >= outer.Bottom - 0.01D && bounds.Top + half <= outer.Top + 0.01D);
        }
    }
}
