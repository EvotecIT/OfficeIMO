using OfficeIMO;
using OfficeIMO.Excel;
using OfficeIMO.Excel.Html;
using OfficeIMO.Html;
using Xunit;
using System.Data;

namespace OfficeIMO.Tests;

public sealed class HtmlExcelNamedTableLossTests {
    [Theory]
    [InlineData(ExcelHtmlExportProfile.SemanticTables)]
    [InlineData(ExcelHtmlExportProfile.VisualReview)]
    public void SavedWorksheetExportRetainsNamedTableLossDiagnostics(ExcelHtmlExportProfile profile) {
        string path = Path.Combine(Path.GetTempPath(), "OfficeIMO-NamedTableExport-" + Guid.NewGuid().ToString("N") + ".xlsx");
        try {
            using var workbook = ExcelDocument.Create();
            var original = AddTableSheet(workbook, "Orders", "OrderItems");
            workbook.Save(path);
            var options = new ExcelHtmlExportOptions { ExportProfile = profile };
            foreach (var result in new[] { original.ConvertToHtmlWithEvidence(options), workbook.ConvertToHtmlWithEvidence(options), workbook.Sheets[0].ConvertToHtmlWithEvidence(options) }) {
                Assert.True(result.Report.HasLoss);
                var omission = Assert.Single(result.Report.NativeDiagnostics, d => d.Source?.StartsWith("excel:table:", StringComparison.Ordinal) == true);
                Assert.Equal("excel:table:Orders/OrderItems", omission.Source);
                Assert.Equal(HtmlConversionDiagnosticCodes.ContentOmitted, omission.Code);
                Assert.Equal(OfficeConversionLossKind.Omission, omission.LossKind);
                Assert.Contains("range=A1:B2", omission.Detail);
            }
        } finally {
            if (File.Exists(path)) File.Delete(path);
        }
    }

    [Theory]
    [InlineData(ExcelHtmlExportProfile.SemanticTables)]
    [InlineData(ExcelHtmlExportProfile.VisualReview)]
    public void RemovedWorksheetExportCannotInspectReplacementTable(ExcelHtmlExportProfile profile) {
        using var workbook = ExcelDocument.Create();
        var original = AddTableSheet(workbook, "Orders", "OrderItems");
        workbook.AddSheet("Plain");
        workbook.RemoveWorksheet("Orders");
        AddTableSheet(workbook, "Orders", "ReplacementItems");
        Assert.Throws<InvalidOperationException>(() => original.ConvertToHtmlWithEvidence(new ExcelHtmlExportOptions { ExportProfile = profile }));
    }

    [Theory]
    [InlineData(false, ExcelHtmlExportProfile.SemanticTables)]
    [InlineData(true, ExcelHtmlExportProfile.SemanticTables)]
    [InlineData(false, ExcelHtmlExportProfile.VisualReview)]
    [InlineData(true, ExcelHtmlExportProfile.VisualReview)]
    public void DeferredNamedTableOmissionIsReported(bool worksheetOnly, ExcelHtmlExportProfile profile) {
        using var workbook = ExcelDocument.Create();
        using var data = new DataSet();
        var table = new DataTable("Orders");
        table.Columns.Add("Item", typeof(string));
        table.Columns.Add("Count", typeof(int));
        table.Rows.Add("Alpha", 2);
        data.Tables.Add(table);
        HtmlTextConversionResult result;
        var options = new ExcelHtmlExportOptions { ExportProfile = profile };
        if (worksheetOnly) {
            var sheet = workbook.AddSheet("Orders");
            sheet.AddTable(table, new OfficeIMO.Excel.ExcelTableOptions { Name = "OrderItems" }, row: 1, column: 1);
            result = sheet.ConvertToHtmlWithEvidence(options);
        } else {
            workbook.InsertDataSet(data, createTables: true);
            result = workbook.ConvertToHtmlWithEvidence(options);
        }
        Assert.True(result.Report.HasLoss);
        var omission = Assert.Single(result.Report.NativeDiagnostics.Where(d => d.Source?.StartsWith("excel:table:", StringComparison.Ordinal) == true));
        Assert.Contains("range=A1:B2", omission.Detail);
    }

    [Theory]
    [InlineData("Plain", false, 0)]
    [InlineData(null, false, 0)]
    [InlineData(null, true, 1)]
    [InlineData("Orders", false, 1)]
    public void VisualNamedTableDiagnosticsFollowSelectedAndHiddenSheetScope(string? selectedSheet, bool includeHidden, int omissionCount) {
        using var workbook = ExcelDocument.Create();
        var orders = AddTableSheet(workbook, "Orders", "OrderItems");
        orders.Hidden(true);
        var plain = workbook.AddSheet("Plain");
        plain.Cell(1, 1).Value("Selected plain value");
        var result = workbook.ConvertToHtmlWithEvidence(new ExcelHtmlExportOptions {
            ExportProfile = ExcelHtmlExportProfile.VisualReview,
            VisualOptions = new ExcelImageExportOptions {
                PageSelector = selectedSheet == null ? null : OfficePageSelector.Parse(selectedSheet),
                HiddenContent = includeHidden ? ExcelHiddenContent.Sheets : ExcelHiddenContent.None
            }
        });
        var omitted = result.Report.NativeDiagnostics.Where(d => d.Source?.StartsWith("excel:table:", StringComparison.Ordinal) == true).ToArray();
        Assert.Equal(omissionCount, omitted.Length);
        if (omissionCount != 0) Assert.True(result.Report.HasLoss);
    }

    [Theory]
    [InlineData(false, ExcelHtmlExportProfile.SemanticTables)]
    [InlineData(true, ExcelHtmlExportProfile.SemanticTables)]
    [InlineData(false, ExcelHtmlExportProfile.VisualReview)]
    [InlineData(true, ExcelHtmlExportProfile.VisualReview)]
    public void NativeTableMetadataOmissionIsReportedPerExportScope(bool worksheetOnly, ExcelHtmlExportProfile profile) {
        using var workbook = ExcelDocument.Create();
        var orders = AddTableSheet(workbook, "Orders", "OrderItems");
        AddTableSheet(workbook, "Inventory", "StockItems");
        var options = new ExcelHtmlExportOptions { ExportProfile = profile };
        var result = worksheetOnly ? orders.ConvertToHtmlWithEvidence(options) : workbook.ConvertToHtmlWithEvidence(options);
        var omitted = result.Report.NativeDiagnostics.Where(d => d.Source?.StartsWith("excel:table:", StringComparison.Ordinal) == true).ToArray();

        Assert.True(result.Report.HasLoss);
        Assert.Equal(worksheetOnly ? 1 : 2, omitted.Length);
        Assert.All(omitted, d => {
            Assert.Equal(HtmlConversionDiagnosticCodes.ContentOmitted, d.Code);
            Assert.Equal(OfficeConversionLossKind.Omission, d.LossKind);
            Assert.Contains("range=A1:B2", d.Detail);
        });
        Assert.Contains(omitted, d => d.Source == "excel:table:Orders/OrderItems");
        if (worksheetOnly) Assert.DoesNotContain(omitted, d => d.Source == "excel:table:Inventory/StockItems");
    }

    [Fact]
    public void UnrelatedPlainWorksheetHasNoNamedTableOmission() {
        using var workbook = ExcelDocument.Create();
        AddTableSheet(workbook, "Orders", "OrderItems");
        var plain = workbook.AddSheet("Plain");
        plain.Cell(1, 1).Value("Preserved plain value");
        var result = plain.ConvertToHtmlWithEvidence();
        Assert.False(result.Report.HasLoss);
        Assert.DoesNotContain(result.Report.NativeDiagnostics, d => d.Source?.StartsWith("excel:table:", StringComparison.Ordinal) == true);
        Assert.Contains("Preserved plain value", result.Value);
    }

    [Fact]
    public void SemanticNamedTableExportReportsLossWhileCellsSurviveNativeReopen() {
        using var source = ExcelDocument.Create();
        AddTableSheet(source, "Orders", "OrderItems");
        var exported = source.ConvertToHtmlWithEvidence();
        Assert.True(exported.Report.HasLoss);
        var imported = HtmlConversionDocument.Parse(exported.Value, new HtmlConversionDocumentOptions { Trust = HtmlInputTrust.Trusted }).ConvertToExcelWithEvidence();
        using var restored = imported.RequireValue();
        using var bytes = new MemoryStream();
        restored.Save(bytes);
        using var reopened = ExcelDocument.Load(new MemoryStream(bytes.ToArray()));
        Assert.Empty(reopened.GetTables());
        Assert.Equal("Item", reopened.Sheets[0].Cell(1, 1).GetValue<string>());
        Assert.Equal("Alpha", reopened.Sheets[0].Cell(2, 1).GetValue<string>());
        Assert.Equal(2, reopened.Sheets[0].Cell(2, 2).GetValue<int>());
    }

    private static ExcelSheet AddTableSheet(ExcelDocument workbook, string sheetName, string tableName) {
        var sheet = workbook.AddSheet(sheetName);
        sheet.Cell(1, 1).Value("Item");
        sheet.Cell(1, 2).Value("Count");
        sheet.Cell(2, 1).Value("Alpha");
        sheet.Cell(2, 2).Value(2);
        sheet.AddTable("A1:B2", true, tableName, ExcelTableStyle.TableStyleMedium9);
        return sheet;
    }
}
