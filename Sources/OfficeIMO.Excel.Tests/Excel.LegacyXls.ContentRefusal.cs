using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Excel {
    [Fact]
    public void LegacyXls_FailPolicyRefusesSparklinesWithoutTouchingTheDestination() {
        using ExcelDocument document = CreateSparklineWorkbook();
        byte[] existing = { 1, 2, 3 };
        string path = Path.Combine(Path.GetTempPath(), "OfficeIMO-refusal-" + Guid.NewGuid().ToString("N") + ".xls");
        File.WriteAllBytes(path, existing);
        try {
            OfficeConversionException fileRefusal = Assert.Throws<OfficeConversionException>(() =>
                document.Save(path, new ExcelSaveOptions { LossPolicy = OfficeLossPolicy.Fail }));
            Assert.Equal(existing, File.ReadAllBytes(path));

            using var stream = new MemoryStream(existing.ToArray());
            OfficeConversionException streamRefusal = Assert.Throws<OfficeConversionException>(() =>
                document.Save(stream, new ExcelSaveOptions { Format = ExcelFileFormat.Xls, LossPolicy = OfficeLossPolicy.Fail }));
            Assert.Equal(existing, stream.ToArray());

            foreach (OfficeConversionException refusal in new[] { fileRefusal, streamRefusal }) {
                Assert.Contains(refusal.Report.Diagnostics, diagnostic =>
                    diagnostic.Code == "xls-write-sparkline" && diagnostic.Message.Contains("'Trend'"));
            }
        } finally {
            File.Delete(path);
        }
    }

    [Fact]
    public void LegacyXls_ReportPolicyWritesTheWorkbookWithoutSparklines() {
        using ExcelDocument document = CreateSparklineWorkbook();
        using var stream = new MemoryStream();

        OfficeConversionReport report = document.Save(stream,
            new ExcelSaveOptions { Format = ExcelFileFormat.Xls, LossPolicy = OfficeLossPolicy.Report });

        Assert.Contains(report.Diagnostics, diagnostic =>
            diagnostic.Code == "xls-write-sparkline" && diagnostic.Severity == OfficeDiagnosticSeverity.Warning);
        stream.Position = 0;
        using ExcelDocument reloaded = ExcelDocument.Load(stream);
        Assert.Equal(2D, reloaded.Sheets[0].Cell(1, 2).GetValue<double>());
    }

    private static ExcelDocument CreateSparklineWorkbook() {
        ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Trend");
        sheet.Cell(1, 1).Value(1);
        sheet.Cell(1, 2).Value(2);
        sheet.AddSparklines("A1:B1", "C1:C1");
        return document;
    }
}
