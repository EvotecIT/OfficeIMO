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

    [Fact]
    public void LegacyXls_OmittedEditToALoadedFileStaysPendingAfterAReportSave() {
        byte[] source;
        using (ExcelDocument created = ExcelDocument.Create()) {
            ExcelSheet sheet = created.AddSheet("Trend");
            sheet.Cell(1, 1).Value(1);
            sheet.Cell(1, 2).Value(2);
            source = created.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xls });
        }
        using ExcelDocument loaded = ExcelDocument.Load(new MemoryStream(source));
        loaded["Trend"].AddSparklines("A1:B1", "C1:C1");
        var report = new ExcelSaveOptions { Format = ExcelFileFormat.Xls, LossPolicy = OfficeLossPolicy.Report };

        using (var first = new MemoryStream()) {
            Assert.Contains(loaded.Save(first, report).Diagnostics, diagnostic => diagnostic.Code == "xls-write-sparkline");
        }

        using var second = new MemoryStream();
        OfficeConversionException refusal = Assert.Throws<OfficeConversionException>(() =>
            loaded.Save(second, new ExcelSaveOptions { Format = ExcelFileFormat.Xls }));
        Assert.Contains(refusal.Report.Diagnostics, diagnostic => diagnostic.Code == "xls-write-sparkline");
        Assert.Contains(loaded.Save(second, report).Diagnostics, diagnostic => diagnostic.Code == "xls-write-sparkline");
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
