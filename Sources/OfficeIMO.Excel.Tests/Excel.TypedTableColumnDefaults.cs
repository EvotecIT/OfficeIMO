using System.Data;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class ExcelTypedTableColumnDefaultsTests {
    [Fact]
    public void EmptyTypedTablesSelectColumnsBeforeCheckingBoundsAndFormattingHeaders() {
        using var document = ExcelDocument.Create();
        var sheet = document.AddSheet("Data");
        int calls = 0;
        var options = new ExcelTableOptions {
            Projection = new OfficeIMO.Data.ObjectFlattenerOptions { MaxColumns = 1, MaxCells = 1 },
            HeaderTransform = name => { calls++; return name + " header"; }
        };
        var empty = new[] { new { Left = 1, Right = 2 } }.Take(0);
        Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() => sheet.AddTable(empty, options));
        Assert.Equal(0, calls);
        options.Projection.Columns = new[] { "Right" };
        var table = sheet.AddTable(empty, options);
        Assert.Single(table.Columns);
        Assert.Equal("Right header", sheet.Cell(1, 1).GetValue<string>());
        Assert.Equal(1, calls);
    }

    [Theory]
    [InlineData(1, 2, 6)]
    [InlineData(2, 1, 6)]
    [InlineData(2, 2, 5)]
    public void FlatTablesCheckProjectionLimitsBeforeInvokingCallbacks(int maxRows, int maxColumns, int maxCells) {
        using var document = ExcelDocument.Create();
        var sheet = document.AddSheet("Data");
        var options = new ExcelTableOptions {
            Projection = new OfficeIMO.Data.ObjectFlattenerOptions { MaxRows = maxRows, MaxColumns = maxColumns, MaxCells = maxCells }
        };
        int calls = 0;
        var columns = new (string Header, Func<int, object?> Selector)[] { ("A", value => ++calls), ("B", value => value) };
        Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() => sheet.AddTable(new[] { 1, 2 }, columns, options));
        using var data = new DataTable();
        data.Columns.Add("A");
        data.Columns.Add("B");
        data.Rows.Add("1", "2");
        data.Rows.Add("3", "4");
        Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() => sheet.AddTable(data, options));
        options.HeaderTransform = name => { calls++; return name; };
        Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() => sheet.AddTable(data, options));
        Assert.Equal(0, calls);
    }

    [Theory]
    [InlineData("typed")]
    [InlineData("data-table")]
    [InlineData("selectors")]
    public void TypedTablesRejectAVisibleCaption(string route) {
        using var document = ExcelDocument.Create();
        var sheet = document.AddSheet("Data");
        var options = new OfficeTableOptions { Caption = "Table 1. Sales" };
        var rows = new[] { new { Name = "North", Amount = 12m } };
        using var data = new DataTable();
        data.Columns.Add("Name", typeof(string));
        data.Rows.Add("North");

        NotSupportedException exception = Assert.Throws<NotSupportedException>(() => route switch {
            "typed" => sheet.AddTable(rows, options),
            "data-table" => sheet.AddTable(data, options),
            _ => sheet.AddTable(new[] { "North" },
                new (string Header, Func<string, object?> Selector)[] { ("Name", value => value) }, options)
        });

        Assert.Contains("no visible caption", exception.Message, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void TypedTablesFitProjectedColumnsAndKeepExplicitWorksheetWidths(bool dataTable) {
        using var document = ExcelDocument.Create();
        var sheet = document.AddSheet("Data");
        sheet.ColumnWidth(3, ExcelColumnWidth.Characters(6));
        sheet.ColumnWidth(6, ExcelColumnWidth.Characters(9));
        var options = new OfficeTableOptions { Include = { "Name", "Amount" }, Order = { "Amount", "Name" } };
        options.Alignments.Add(OfficeAlignment.Center);
        ExcelTable table;
        const string name = "Northwind international sales division";
        if (dataTable) {
            using var rows = new DataTable();
            rows.Columns.Add("Name", typeof(string));
            rows.Columns.Add("Amount", typeof(decimal));
            rows.Columns.Add("Ignored", typeof(string));
            rows.Rows.Add(name, 123m, "Unused");
            table = sheet.AddTable(rows, options, row: 4, column: 3);
        } else {
            table = sheet.AddTable(new[] { new { Name = name, Amount = 123m, Ignored = "Unused" } },
                options, row: 4, column: 3);
        }
        Assert.Equal("C4:D5", table.Range);
        using var output = new MemoryStream();
        document.Save(output);
        output.Position = 0;
        using var saved = SpreadsheetDocument.Open(output, false);
        var worksheet = saved.WorkbookPart!.WorksheetParts.Single().Worksheet;
        var columns = worksheet.GetFirstChild<Columns>()!.Elements<Column>().ToArray();
        double Width(uint index) => columns.Single(column => column.Min!.Value <= index && column.Max!.Value >= index).Width!.Value;
        Assert.Equal(6, Width(3));
        Assert.True(Width(4) > 20, "The long projected text should receive a fitted native column width.");
        Assert.Equal(9, Width(6));
        Assert.True(sheet.TryGetCellText(5, 4, out string text));
        Assert.Equal(name, text);
    }
}
