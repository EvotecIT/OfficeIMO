using System.Text;
using OfficeIMO.Csv;
using OfficeIMO.Data.Parquet;
using OfficeIMO.Excel;

namespace OfficeIMO.Tests;

public sealed class TabularInteropTests {
    [Fact]
    public void TransfersRowsFromCsvToExcelAndBackThroughReaders() {
        using var csv = new MemoryStream(Encoding.UTF8.GetBytes("Id,Label\n42,Słownik\n7,Różowy\n"));
        using var parquet = new MemoryStream();
        using (var csvRows = CsvDocument.OpenReader(csv, new CsvLoadOptions { InferSchema = true }))
            ParquetFile.Write(parquet, csvRows);

        using var xlsx = new MemoryStream();
        using (var reader = ParquetFile.Open(parquet))
        using (var writer = ExcelDocument.CreateWriter(xlsx, new ExcelWriterOptions { CreateTable = true, LeaveOpen = true }))
            writer.WriteTable("Data", reader);

        xlsx.Position = 0;
        using var fromExcel = new MemoryStream();
        using (var worksheet = ExcelDocument.OpenReader(xlsx, new ExcelReaderOptions { InferSchema = true }))
            ParquetFile.Write(fromExcel, worksheet);

        using var reconstructed = ParquetFile.Open(fromExcel);
        using var result = new StringWriter(System.Globalization.CultureInfo.InvariantCulture);
        using (var csvWriter = CsvDocument.CreateWriter(result, new CsvWriterOptions { LeaveOpen = true })) csvWriter.WriteDataReader(reconstructed);
        var lines = result.ToString().Replace("\r\n", "\n").Trim().Split('\n');
        Assert.Equal(new[] { "Id,Label", "42,Słownik", "7,Różowy" }, lines);
    }

    [Fact]
    public void ExportsInferredDecimalsAsNumbers() {
        var table = new System.Data.DataTable();
        table.Columns.Add("Amount", typeof(decimal));
        table.Rows.Add(-12.34m);
        table.Rows.Add(decimal.MaxValue);
        using var parquet = new MemoryStream();
        using (var rows = table.CreateDataReader()) ParquetFile.Write(parquet, rows);

        parquet.Position = 0;
        using var reader = ParquetFile.Open(parquet);
        using var result = new StringWriter(System.Globalization.CultureInfo.InvariantCulture);
        using (var csvWriter = CsvDocument.CreateWriter(result, new CsvWriterOptions { LeaveOpen = true })) csvWriter.WriteDataReader(reader);
        var lines = result.ToString().Replace("\r\n", "\n").Trim().Split('\n');
        Assert.Equal(new[] {
            "Amount",
            "-12.3400000000000000000000000000",
            "79228162514264337593543950335.0000000000000000000000000000"
        }, lines);
    }

    [Fact]
    public void DataTableLoadsTextNumbersAndBinary() {
        ParquetField[] schema = {
            ParquetField.Primitive("id", ParquetType.Int32, false), ParquetField.Primitive("name", ParquetType.String),
            ParquetField.Primitive("data", ParquetType.Binary)
        };
        object?[][] rows = { new object?[] { 1, "Łódź", new byte[] { 1, 2 } }, new object?[] { 2, null, null } };
        using var file = new MemoryStream();
        ParquetFile.Write(file, rows, schema, row => row);
        file.Position = 0;

        using var table = new System.Data.DataTable();
        using (var reader = ParquetFile.Open(file)) table.Load(reader);

        Assert.Equal(rows[0], table.Rows[0].ItemArray);
        Assert.Equal(new object[] { 2, DBNull.Value, DBNull.Value }, table.Rows[1].ItemArray);
    }
}
