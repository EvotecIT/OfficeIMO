using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using OfficeIMO.Excel.Xlsb;
using OfficeIMO.Excel.Xlsb.Write;
using Xunit;
using ExcelTableStyle = OfficeIMO.Excel.ExcelTableStyle;

namespace OfficeIMO.Tests;

public partial class Excel {
    [Fact]
    public void Batch19_MalformedStructuredRangeDoesNotResolveMissingEndpoint() {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Malformed");
        sheet.Cell(1, 1).Value("A");
        sheet.Cell(1, 2).Value("B");
        sheet.Cell(2, 1).Value(1D);
        sheet.Cell(2, 2).Value(2D);
        sheet.AddTable("A1:B2", hasHeaderRow: true, name: "Sales", style: ExcelTableStyle.TableStyleMedium2);
        sheet.Cell(2, 4).Formula("SUM(Sales[[B]:])");
        sheet.Cell(2, 5).Formula("SUM(Sales[@[B]:])");

        ExcelFormulaDependencyGraph graph = document.InspectFormulas().DependencyGraph;

        Assert.Empty(Assert.IsType<ExcelFormulaDependencyNode>(graph.FindNode("Malformed", "D2")).Dependencies);
        Assert.Empty(Assert.IsType<ExcelFormulaDependencyNode>(graph.FindNode("Malformed", "E2")).Dependencies);
    }

    [Fact]
    public void Batch19_LegacyXlsSaveCoalescesDuplicateCellCoordinatesLastWins() {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Duplicates");
        ExcelGridRow row = sheet.GetOrCreateSheetData().AppendRow();
        row.RowIndex = 1U;
        row.Append(new ExcelGridCell { Reference = "A1", ValueType = ExcelCellValueType.String, ValueText = "first" });
        row.Append(new ExcelGridCell { Reference = "A1", ValueType = ExcelCellValueType.String, ValueText = "last" });

        byte[] payload = document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xls });
        using ExcelDocument loaded = ExcelDocument.Load(new MemoryStream(payload, writable: false));

        Assert.True(loaded["Duplicates"].TryGetCellText(1, 1, out string? value));
        Assert.Equal("last", value);
    }

    [Fact]
    public void Batch19_LegacyXlsSaveRemovesEarlierDuplicateWhenLastCellIsBlank() {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Duplicates");
        ExcelGridRow row = sheet.GetOrCreateSheetData().AppendRow();
        row.RowIndex = 1U;
        row.Append(new ExcelGridCell { Reference = "A1", ValueType = ExcelCellValueType.String, ValueText = "stale" });
        row.Append(new ExcelGridCell { Reference = "A1" });

        byte[] payload = document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xls });
        using ExcelDocument loaded = ExcelDocument.Load(new MemoryStream(payload, writable: false));

        Assert.False(loaded["Duplicates"].TryGetCellText(1, 1, out _));
    }

    [Fact]
    public void Batch19_XlsbRewriteEnforcesActualUnreferencedPartSize() {
        byte[] source = PackageEntries.Add(
            CreateMinimalXlsbPackage(),
            "xl/media/unreferenced.bin",
            Enumerable.Repeat((byte)0x41, 2_048).ToArray());

        OfficeIMO.OfficeLimitExceededException exception = Assert.Throws<OfficeIMO.OfficeLimitExceededException>(
            () => XlsbNativePackageWriter.RewritePackage(
                source,
                new Dictionary<string, byte[]>(),
                maxPartBytes: 1_024,
                maxPackageBytes: 128 * 1_024));
        Assert.Contains("configured rewrite limit", exception.Message, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public void Batch19_XlsbRewriteRejectsUnsafeAddedPartName() {
        byte[] source = CreateMinimalXlsbPackage();

        InvalidDataException exception = Assert.Throws<InvalidDataException>(
            () => XlsbNativePackageWriter.RewritePackage(
                source,
                new Dictionary<string, byte[]> { ["../outside.rels"] = Array.Empty<byte>() },
                maxPartBytes: 1_024,
                maxPackageBytes: 128 * 1_024));

        Assert.Contains("not safe", exception.Message, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public void Batch19_XlsbRewriteChargesAddedPartAgainstBudget() {
        byte[] source = CreateMinimalXlsbPackage();

        OfficeIMO.OfficeLimitExceededException exception = Assert.Throws<OfficeIMO.OfficeLimitExceededException>(
            () => XlsbNativePackageWriter.RewritePackage(
                source,
                new Dictionary<string, byte[]> {
                    ["xl/worksheets/_rels/sheet1.bin.rels"] = new byte[2_048]
                },
                maxPartBytes: 1_024,
                maxPackageBytes: 128 * 1_024));

        Assert.Contains("configured rewrite limit", exception.Message, StringComparison.OrdinalIgnoreCase);
    }
}
