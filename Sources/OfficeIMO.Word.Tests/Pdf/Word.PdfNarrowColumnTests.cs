using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Word {
    [Fact]
    public void PdfExport_NarrowColumnsBreakTheirWordsWhereWordDoes() {
        string source = Path.Combine(_directoryDocuments, "sample1.docx");
        string output = Path.Combine(_directoryWithFiles, "Sample1NarrowColumns.pdf");
        using (WordDocument document = WordDocument.Load(source)) document.SaveAsPdf(output);

        using var pdf = PdfPigDocument.Open(output);
        var page3 = pdf.GetPage(3).GetWords().ToArray();
        var point = page3.Where(word => word.Text == "Point").OrderBy(word => word.BoundingBox.Left).Last();
        Assert.Contains(page3, word => word.Text == "E" && Math.Abs(word.BoundingBox.Bottom - point.BoundingBox.Bottom) < 1D);

        // Word breaks "Sun" and "15" in the narrower columns of the calendar, but keeps these whole.
        string[] calendar = pdf.GetPage(4).GetWords().Select(word => word.Text).ToArray();
        foreach (string whole in new[] { "Mon", "Fri", "Sat", "10", "17", "24", "31" }) Assert.Contains(whole, calendar);
    }
}
