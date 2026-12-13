using OfficeIMO.Drawing;
using OfficeIMO.Excel;
using OfficeIMO.Pdf;
using OfficeIMO.Rtf;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using OfficeIMO.Word.Rtf;

namespace OfficeIMO.Tests;

/// <summary>When a conversion hands its report to <see cref="OfficeOutputOptions.OnReport"/>.</summary>
public sealed class OfficeReportDeliveryTests {
    [Fact]
    public async Task OnlyCallsThatReturnTheValueAloneDeliverTheReport() {
        using WordDocument document = WordDocument.Create();
        document.AddParagraph("Nothing here is lost");
        var reports = new List<OfficeConversionReport>();
        var pdf = new WordPdfExportOptions { OnReport = reports.Add };
        var word = new WordSaveOptions { OnReport = reports.Add };

        using (document.ToPdf(pdf)) { }
        Assert.False(Assert.Single(reports).HasLoss);
        document.ToBytes(word);
        Assert.Equal(2, reports.Count);

        using var output = new MemoryStream();
        document.SaveAsPdf(output, pdf);
        await document.SaveAsPdfAsync(new MemoryStream(), pdf);
        OfficeConversionResult<PdfDocument> result = await document.ToPdfAsync(pdf);
        result.Value.Dispose();
        document.Save(new MemoryStream(), word);
        Assert.Equal(2, reports.Count);
    }

    [Fact]
    public void RefusedConversionDeliversTheReportTheExceptionCarries() {
        using WordDocument document = WordDocument.Create();
        document.AddParagraph("Chart").AddChart(OfficeChartType.Pie, new OfficeChartData(["A", "B"], [new OfficeSeries("Share", [1D, 2D])]));
        var reports = new List<OfficeConversionReport>();

        OfficeConversionException refused = Assert.ThrowsAny<OfficeConversionException>(() =>
            document.ToRtf(new WordRtfExportOptions { LossPolicy = OfficeLossPolicy.Fail, OnReport = reports.Add }));

        Assert.True(refused.Report.HasLoss);
        Assert.Same(refused.Report, Assert.Single(reports));
    }

    [Fact]
    public void LoadDeliversTheReportAndAFailingCallbackLeavesTheFileAlone() {
        string path = Path.Combine(Path.GetTempPath(), "officeimo-report-" + Guid.NewGuid().ToString("N") + ".xlsx");
        try {
            using (ExcelDocument created = ExcelDocument.Create()) {
                created.AddSheet("Data").Cell(1, 1).Value(1);
                created.Save(path);
            }
            byte[] before = File.ReadAllBytes(path);
            var reports = new List<OfficeConversionReport>();

            using (ExcelDocument loaded = ExcelDocument.Load(path, new ExcelLoadOptions { OnReport = reports.Add })) {
                Assert.Equal("Data", Assert.Single(loaded.Sheets).Name);
            }
            Assert.False(Assert.Single(reports).HasLoss);

            Assert.Throws<FormatException>(() => ExcelDocument.Load(path, new ExcelLoadOptions {
                PersistenceMode = DocumentPersistenceMode.SaveOnDispose, OnReport = _ => throw new FormatException("Rejected by the caller")
            }));
            Assert.Equal(before, File.ReadAllBytes(path));
            using FileStream released = File.Open(path, FileMode.Open, FileAccess.ReadWrite, FileShare.None);
        } finally {
            File.Delete(path);
        }
    }
}
