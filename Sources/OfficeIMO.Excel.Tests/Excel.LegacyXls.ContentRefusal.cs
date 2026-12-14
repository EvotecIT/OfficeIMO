using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Excel {
    [Theory]
    [InlineData(OfficeLossPolicy.Fail)]
    [InlineData(OfficeLossPolicy.Report)]
    public void LegacyXls_ContentTheWriterCannotHoldRefusesTheSaveUnderEveryLossPolicy(OfficeLossPolicy lossPolicy) {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Trend");
        sheet.Cell(1, 1).Value(1);
        sheet.Cell(1, 2).Value(2);
        sheet.AddSparklines("A1:B1", "C1:C1");
        byte[] existing = { 1, 2, 3 };
        string path = Path.Combine(Path.GetTempPath(), "OfficeIMO-refusal-" + Guid.NewGuid().ToString("N") + ".xls");
        File.WriteAllBytes(path, existing);
        try {
            OfficeConversionException fileRefusal = Assert.Throws<OfficeConversionException>(() =>
                document.Save(path, new ExcelSaveOptions { LossPolicy = lossPolicy }));
            Assert.Equal(existing, File.ReadAllBytes(path));

            using var stream = new MemoryStream(existing.ToArray());
            OfficeConversionException streamRefusal = Assert.Throws<OfficeConversionException>(() =>
                document.Save(stream, new ExcelSaveOptions { Format = ExcelFileFormat.Xls, LossPolicy = lossPolicy }));
            Assert.Equal(existing, stream.ToArray());

            foreach (OfficeConversionException refusal in new[] { fileRefusal, streamRefusal }) {
                OfficeDiagnostic diagnostic = Assert.Single(refusal.Report.Diagnostics);
                Assert.Equal("xls-write-unsupported-content", diagnostic.Code);
                Assert.Equal(OfficeDiagnosticSeverity.Error, diagnostic.Severity);
                NotSupportedException cause = Assert.IsType<NotSupportedException>(refusal.InnerException);
                Assert.Equal(cause.Message, diagnostic.Message);
                Assert.Contains("sparklines on worksheet 'Trend'", diagnostic.Message);
            }
        } finally {
            File.Delete(path);
        }
    }
}
