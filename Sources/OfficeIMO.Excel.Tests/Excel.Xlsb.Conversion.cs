using System.IO.Compression;
using OfficeIMO.Drawing;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Excel {
    [Fact]
    public void Xlsb_ConversionRefusesContentTheWorkbookDoesNotShow() {
        string plain = Path.Combine(AppContext.BaseDirectory, "Documents", "XlsbCorpus", "excel-generated", "basic-values-formula.xlsb");
        string folder = Path.Combine(_directoryWithFiles, Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(folder);
        string source = Path.Combine(folder, "custom-views.xlsb"), target = Path.Combine(folder, "target.xlsx");
        File.Copy(plain, source);
        // A list of custom views (BrtBeginUserShViews), which the workbook model doesn't hold, goes before the sheet's end record.
        using (ZipArchive archive = ZipFile.Open(source, ZipArchiveMode.Update)) {
            ZipArchiveEntry entry = archive.GetEntry("xl/worksheets/sheet1.bin")!;
            using var sheet = new MemoryStream();
            using (Stream input = entry.Open()) input.CopyTo(sheet);
            byte[] bytes = sheet.ToArray();
            Assert.Equal(new byte[] { 0x82, 0x01, 0x00 }, bytes.Skip(bytes.Length - 3));
            entry.Delete();
            using Stream output = archive.CreateEntry("xl/worksheets/sheet1.bin").Open();
            output.Write(bytes, 0, bytes.Length - 3);
            output.Write(new byte[] { 0xA6, 0x03, 0x00, 0x82, 0x01, 0x00 }, 0, 6);
        }

        // The bookkeeping records Excel writes into every file are no loss.
        Assert.False(ExcelDocument.Convert(plain, Path.Combine(folder, "plain.xlsx")).Report.Compatibility.Findings
            .Any(finding => finding.Code == OfficeDiagnosticCodes.XlsbUnprojectedRecord));
        ExcelDocumentConversionException blocked = Assert.Throws<ExcelDocumentConversionException>(() => ExcelDocument.Convert(source, target));
        Assert.Equal(OfficeConversionFailureReason.DataLossBlocked, blocked.Reason);
        Assert.False(File.Exists(target));
        OfficeCompatibilityFinding finding = Assert.Single(blocked.Result.Report.Compatibility.Findings,
            item => item.Code == OfficeDiagnosticCodes.XlsbUnprojectedRecord);
        Assert.Equal(OfficeCompatibilityState.Blocked, finding.State);
        Assert.NotNull(finding.SourceLocation);

        using (ExcelDocument workbook = ExcelDocument.Load(source)) {
            Assert.Throws<OfficeConversionException>(() => workbook.SaveCopy(target));
            Assert.False(File.Exists(target));
            Assert.True(workbook.SaveCopy(target, new ExcelSaveOptions { LossPolicy = OfficeLossPolicy.Report }).HasLoss);
        }
        Assert.Equal(OfficeCompatibilityState.Dropped, Assert.Single(ExcelDocument.Convert(source, Path.Combine(folder, "allowed.xlsx"),
            new ExcelDocumentConversionOptions { LossPolicy = OfficeConversionLossPolicy.Allow }).Report.Compatibility.Findings,
            item => item.Code == OfficeDiagnosticCodes.XlsbUnprojectedRecord).State);
    }
}
