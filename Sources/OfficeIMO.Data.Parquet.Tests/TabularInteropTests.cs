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
        using (var csvRows = CsvDocument.OpenReader(csv, new CsvReaderOptions { InferSchema = true }))
            ParquetDocument.Write(parquet, csvRows);

        using var xlsx = new MemoryStream();
        using (var reader = ParquetDocument.Open(parquet))
        using (var writer = ExcelDocument.CreateWriter(xlsx, leaveOpen: true))
            writer.WriteTable("Data", reader);

        xlsx.Position = 0;
        using var fromExcel = new MemoryStream();
        using (var worksheet = ExcelDocument.OpenReader(xlsx, new ExcelReaderOptions { InferSchema = true }))
            ParquetDocument.Write(fromExcel, worksheet);

        using var reconstructed = ParquetDocument.Open(fromExcel);
        using var result = new StringWriter(System.Globalization.CultureInfo.InvariantCulture);
        CsvDocument.WriteDataReader(result, reconstructed);
        var lines = result.ToString().Replace("\r\n", "\n").Trim().Split('\n');
        Assert.Equal(new[] { "Id,Label", "42,Słownik", "7,Różowy" }, lines);
    }
}
