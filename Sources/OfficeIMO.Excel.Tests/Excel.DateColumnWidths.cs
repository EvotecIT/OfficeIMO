using System.Data;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests;

/// <summary>Contracts of the widths that inserted date columns get so that Excel doesn't show ########.</summary>
public class ExcelDateColumnWidths {
    private const double DateAndTime = 18D;

    [Theory]
    [InlineData("table", false)]
    [InlineData("table", true)]
    [InlineData("objects", false)]
    [InlineData("objects", true)]
    [InlineData("reader", false)]
    [InlineData("reader", true)]
    public void Date_columns_get_a_width_in_every_format(string source, bool secondSheet) {
        foreach (ExcelFileFormat format in new[] { ExcelFileFormat.Xlsx, ExcelFileFormat.Xlsb, ExcelFileFormat.Xls }) AssertDateWidth(source, secondSheet, format);
    }

    private static void AssertDateWidth(string source, bool secondSheet, ExcelFileFormat format) {
        using var document = ExcelDocument.Create();
        if (secondSheet) document.AddSheet("First").CellValue(1, 1, "x");
        ExcelSheet sheet = document.AddSheet("Data");
        DataTable table = Table();
        if (source == "table") sheet.InsertDataTable(table);
        else if (source == "objects") sheet.InsertObjects(table.Rows.Cast<DataRow>(), ("Name", row => row[0]), ("When", row => row[1]), ("Count", row => row[2]));
        else sheet.InsertDataReader(table.CreateDataReader(), createTable: false);

        // A later format is written from the materialized sheet, so the first save is of the format under test.
        foreach (ExcelFileFormat target in new[] { format, ExcelFileFormat.Xlsx }) {
            using var saved = ExcelDocument.Load(new MemoryStream(document.ToBytes(target)));
            Assert.True(saved["Data"].GetColumnDefinitions().Count == 1, format.ToString());
            ExcelColumnInfo column = saved["Data"].GetColumnDefinitions()[0];
            Assert.Equal((2, 2, true), (column.StartIndex, column.EndIndex, column.CustomWidth));
            // A small block of objects beside another sheet is written as single cells, which get the short date.
            Assert.Contains(column.StoredWidth!.Value, new[] { DateAndTime, 12D });
        }
    }

    [Fact]
    public void A_width_of_the_caller_stays_and_others_fit_their_dates() {
        using var document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Data");
        sheet.SetColumnWidths(new Dictionary<int, ExcelColumnWidth> { [2] = ExcelColumnWidth.Characters(5) });
        sheet.InsertDataTable(Table());
        sheet.InsertDataTable(Table(), startRow: 1, startColumn: 5);
        Assert.Equal(new[] { (2, 5D), (6, DateAndTime) }, Widths(document));
        sheet.SetColumnWidths(new Dictionary<int, ExcelColumnWidth> { [6] = ExcelColumnWidth.Characters(30) });
        Assert.Equal(new[] { (2, 5D), (6, 30D) }, Widths(document));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void A_width_that_the_caller_sets_again_belongs_to_the_caller(bool several) {
        using var document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Data");
        sheet.CellValue(1, 1, "x");
        InsertShortDates(sheet);
        ExcelColumnWidth width = ExcelColumnWidth.Characters(12);
        if (several) sheet.SetColumnWidths(new Dictionary<int, ExcelColumnWidth> { [2] = width });
        else sheet.SetColumnWidth(2, width);
        sheet.InsertDataReader(Table().CreateDataReader(), startRow: 10, createTable: false);
        Assert.Equal(new[] { (2, 12D) }, Widths(document));
    }

    [Fact]
    public void A_column_widened_for_short_dates_grows_for_times_beside_a_wide_default() {
        using var document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Data");
        sheet.CellValue(1, 1, "x");
        InsertShortDates(sheet);
        sheet.SetDefaultColumnWidth(ExcelColumnWidth.Characters(25));
        sheet.InsertDataReader(Table().CreateDataReader(), startRow: 10, createTable: false);
        Assert.Equal(new[] { (2, DateAndTime) }, Widths(document));
    }

    private static void InsertShortDates(ExcelSheet sheet) {
        sheet.InsertObjects(Table().Rows.Cast<DataRow>(), includeHeaderRow: true, startRow: 3, ("Name", row => row[0]), ("When", row => row[1]));
    }

    [Fact]
    public void A_wider_default_width_stays() {
        using var document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Data");
        sheet.SetDefaultColumnWidth(ExcelColumnWidth.Characters(25));
        sheet.InsertDataTable(Table());
        Assert.Empty(Widths(document));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void AutoFit_still_measures_a_widened_column(bool reload) {
        var table = new DataTable();
        table.Columns.Add("When the long shipment was finally delivered", typeof(DateTime));
        table.Rows.Add(new DateTime(2026, 12, 30));
        using var document = ExcelDocument.Create();
        document.AddSheet("Data").InsertDataTable(table);
        using var target = reload ? ExcelDocument.Load(new MemoryStream(document.ToBytes())) : document;
        target["Data"].AutoFitColumns();
        Assert.True(Assert.Single(Widths(target)).Width > 30D);
    }

    [Fact]
    public void Streamed_columns_take_the_width_from_the_reader_or_the_format() {
        using var output = new MemoryStream();
        using (ExcelWorkbookWriter writer = ExcelDocument.CreateWriter(output, new ExcelWriterOptions {
            Styles = new Dictionary<string, ExcelStyleDefinition> { ["Day"] = new() { NumberFormat = "yyyy-mm-dd" }, ["Money"] = new() { NumberFormat = "0.00" } },
            ColumnStyles = new Dictionary<int, string> { [1] = "Day", [3] = "Money" }
        })) writer.WriteTable("Data", Table().CreateDataReader());
        using var saved = ExcelDocument.Load(new MemoryStream(output.ToArray()));
        Assert.Equal(new[] { (1, 12D), (2, DateAndTime), (3, 8.43D) }, Widths(saved));
    }

    [Theory]
    [InlineData(ExcelFileFormat.Xlsx)]
    [InlineData(ExcelFileFormat.Xlsb)]
    [InlineData(ExcelFileFormat.Xls)]
    public void Streamed_rows_take_the_width_from_their_declared_types(ExcelFileFormat format) {
        using var output = new MemoryStream();
        using (ExcelWorkbookWriter writer = ExcelDocument.CreateWriter(output, new ExcelWriterOptions { Format = format })) {
            writer.WriteTable("Table", Table());
            writer.WriteTable("Rows", new[] { new Visit("A", new DateTime(2026, 12, 30, 14, 30, 0)) });
        }
        using var saved = ExcelDocument.Load(new MemoryStream(output.ToArray()));
        foreach (ExcelSheet sheet in saved.Sheets) {
            ExcelColumnInfo column = Assert.Single(sheet.GetColumnDefinitions());
            Assert.Equal((2, 2, DateAndTime), (column.StartIndex, column.EndIndex, column.StoredWidth!.Value));
        }
    }

    public sealed record Visit(string Name, DateTime? When);

    private static DataTable Table() {
        var table = new DataTable("Data");
        table.Columns.Add("Name", typeof(string));
        table.Columns.Add("When", typeof(DateTime));
        table.Columns.Add("Count", typeof(int));
        for (int i = 0; i < 3; i++) table.Rows.Add("Row " + i, new DateTime(2026, 12, 28 + i, 14, 30, 0), i);
        return table;
    }

    private static (int Column, double Width)[] Widths(ExcelDocument document) {
        using var saved = ExcelDocument.Load(new MemoryStream(document.ToBytes()));
        return saved.Sheets[saved.Sheets.Count - 1].GetColumnDefinitions().Select(column => (column.StartIndex, Math.Round(column.StoredWidth!.Value, 2))).ToArray();
    }
}
