using System.Data;
using OfficeIMO;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class ExcelWorksheetTableInspectionTests {
    [Fact]
    public void TableInspectionRefreshesAfterChangingTableColumnsAndRenamingTheSheet() {
        using var workbook = ExcelDocument.Create();
        var sheet = workbook.AddSheet("Orders");
        sheet.Cell(1, 1).SetValue("Item");
        sheet.Cell(1, 2).SetValue("Count");
        sheet.Cell(2, 1).SetValue("Alpha");
        sheet.Cell(2, 2).SetValue(2);
        sheet.AddTable("A1:B2", true, "OrderItems", ExcelTableStyle.TableStyleMedium9);

        var before = Assert.Single(sheet.GetTables());
        Assert.Equal(new[] { "Item", "Count" }, before.Columns.Select(column => column.Name));
        sheet.SetTableSchema("OrderItems", new[] { "Item", "Quantity" });
        Assert.Equal(new[] { "Item", "Quantity" }, Assert.Single(sheet.GetTables()).Columns.Select(column => column.Name));

        sheet.Name = "Current Orders";
        Assert.Equal("Current Orders", Assert.Single(sheet.GetTables()).SheetName);
        Assert.Equal("Orders", before.SheetName);
        Assert.Equal("Count", before.Columns[1].Name);
    }

    [Fact]
    public void RemovedWorksheetDoesNotInspectReplacementWithSameName() {
        using var workbook = ExcelDocument.Create();
        var original = workbook.AddSheet("Orders");
        workbook.AddSheet("Plain");
        workbook.RemoveWorksheet("Orders");
        var replacement = workbook.AddSheet("Orders");
        replacement.Cell(1, 1).SetValue("Item");
        replacement.Cell(2, 1).SetValue("Beta");
        replacement.AddTable("A1:A2", true, "ReplacementItems", ExcelTableStyle.TableStyleMedium9);
        Assert.Throws<System.InvalidOperationException>(() => original.GetTables());
        Assert.Equal("ReplacementItems", Assert.Single(replacement.GetTables()).Name);
    }

    [Fact]
    public void SavedPackageRetainsWorksheetInspectionAndFreshHandleKeepsMetadata() {
        string path = Path.Combine(Path.GetTempPath(), "OfficeIMO-TableInspection-" + System.Guid.NewGuid().ToString("N") + ".xlsx");
        try {
            using var workbook = ExcelDocument.Create();
            var sheet = workbook.AddSheet("Orders");
            sheet.Cell(1, 1).SetValue("Item");
            sheet.Cell(2, 1).SetValue("Alpha");
            sheet.AddTable("A1:A2", true, "OrderItems", ExcelTableStyle.TableStyleMedium9);
            workbook.Save(path);
            Assert.Equal("OrderItems", Assert.Single(sheet.GetTables()).Name);
            Assert.Equal("OrderItems", Assert.Single(workbook.Sheets[0].GetTables()).Name);
            Assert.Equal("OrderItems", Assert.Single(workbook.GetTables()).Name);
        } finally {
            if (File.Exists(path)) File.Delete(path);
        }
    }

    [Fact]
    public void WorksheetSnapshotIncludesDeferredDataTableDefinition() {
        using var workbook = ExcelDocument.Create();
        var sheet = workbook.AddSheet("Orders");
        sheet.AddTable(CreateOrders(), new OfficeIMO.Excel.ExcelTableOptions { Name = "OrderItems" }, row: 1, column: 1);
        var table = Assert.Single(sheet.GetTables());
        Assert.Equal("OrderItems", table.Name);
        Assert.Equal("A1:B2", table.Range);
        Assert.Equal(new[] { "Item", "Count" }, table.Columns.Select(c => c.Name));
    }

    [Fact]
    public void WorkbookSnapshotIncludesDeferredDataSetDefinitions() {
        using var workbook = ExcelDocument.Create();
        using var data = new DataSet();
        data.Tables.Add(CreateOrders());
        workbook.InsertDataSet(data, createTables: true);
        var table = Assert.Single(workbook.GetTables());
        Assert.Equal("Orders", table.SheetName);
        Assert.Equal("A1:B2", table.Range);
        Assert.True(table.HasAutoFilter);
    }

    private static DataTable CreateOrders() {
        var table = new DataTable("Orders");
        table.Columns.Add("Item", typeof(string));
        table.Columns.Add("Count", typeof(int));
        table.Rows.Add("Alpha", 2);
        return table;
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void WorksheetSnapshotKeepsNativeMetadataAndExcludesOtherSheets(bool reopen) {
        using var source = ExcelDocument.Create();
        var orders = source.AddSheet("Orders");
        var stock = source.AddSheet("Stock");
        var plain = source.AddSheet("Plain");
        foreach (var sheet in new[] { orders, stock }) {
            sheet.Cell(1, 1).SetValue("Item");
            sheet.Cell(1, 2).SetValue("Count");
            sheet.Cell(2, 1).SetValue("Alpha");
            sheet.Cell(2, 2).SetValue(2);
        }
        orders.AddTable("A1:B2", true, "OrderItems", ExcelTableStyle.TableStyleMedium9);
        stock.AddTable("A1:B2", true, "StockItems", ExcelTableStyle.TableStyleMedium2);
        plain.Cell(1, 1).SetValue("Not a named table");
        using var bytes = new MemoryStream();
        source.Save(bytes);
        using var opened = reopen ? ExcelDocument.Load(new MemoryStream(bytes.ToArray()),
            new ExcelLoadOptions { AccessMode = DocumentAccessMode.ReadOnly }) : null;
        var workbook = opened ?? source;
        Assert.Equal(2, workbook.GetTables().Count);
        var table = Assert.Single(workbook.Sheets[0].GetTables());
        Assert.Equal("OrderItems", table.Name);
        Assert.Equal("Orders", table.SheetName);
        Assert.Equal(0, table.SheetIndex);
        Assert.Equal("A1:B2", table.Range);
        Assert.Equal("TableStyleMedium9", table.StyleName);
        Assert.True(table.HasAutoFilter);
        Assert.Equal(new[] { "Item", "Count" }, table.Columns.Select(c => c.Name));
        Assert.Equal("StockItems", Assert.Single(workbook.Sheets[1].GetTables()).Name);
        Assert.Empty(workbook.Sheets[2].GetTables());
    }
}
