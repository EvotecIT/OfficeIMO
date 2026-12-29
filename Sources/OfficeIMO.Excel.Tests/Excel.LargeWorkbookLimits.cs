using System.Data;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class ExcelLargeWorkbookLimitTests {
    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void XlsbKeepsMoreThanAHundredThousandRows(bool fromTable) {
        const int Rows = 150_000;
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Data");
        if (fromTable) {
            var table = new DataTable();
            table.Columns.Add("Number", typeof(double));
            for (int row = 2; row <= Rows; row++) table.Rows.Add((double)row);
            sheet.InsertDataTable(table);
        } else {
            sheet.SetValues(Enumerable.Range(1, Rows).Select(row => (row, 1, (object)(double)row)));
            // Formatting needs the general writer.
            sheet.Cell(1, 1).Bold();
        }

        var save = new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb };
        // A new workbook is streamed; saving it to a file also reads the result back.
        byte[] streamed = document.ToBytes(save);
        Assert.Equal(fromTable, document.LastSaveDiagnostics.Writer == ExcelSavePackageWriter.NativeBinaryDirectPackage);
        string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xlsb");
        try {
            document.Save(path);
            Assert.Equal(fromTable, document.LastSaveDiagnostics.Writer == ExcelSavePackageWriter.NativeBinaryDirectPackage);
            using ExcelDocument saved = ExcelDocument.Load(path);
            Assert.True(saved.Sheets[0].TryGetCellText(Rows, 1, out string? text));
            Assert.Equal("150000", text);
        } finally {
            File.Delete(path);
        }

        using ExcelDocument reopened = ExcelDocument.Load(new MemoryStream(streamed));
        Assert.True(reopened.Sheets[0].TryGetCellText(Rows, 1, out string? last));
        Assert.Equal("150000", last);

        // An edited workbook is written by changing the loaded package.
        reopened.Sheets[0].Cell(1, 1).Value(7d);
        using ExcelDocument edited = ExcelDocument.Load(new MemoryStream(reopened.ToBytes(save)));
        Assert.True(edited.Sheets[0].TryGetCellText(1, 1, out string? first));
        Assert.Equal("7", first);
        Assert.True(edited.Sheets[0].TryGetCellText(Rows, 1, out last));
        Assert.Equal("150000", last);
    }
}
