#if NET10_0_OR_GREATER
using System.Data;
using System.Globalization;
using BenchmarkDotNet.Attributes;
using LargeXlsx;
using OfficeIMO.Benchmarks;
using SpreadCheetah;

namespace OfficeIMO.Excel.Benchmarks;

/// <summary>
/// A SQLite query written to an in-memory XLSX workbook, including the time the database needs to run it. Binary values
/// become Base64 or hexadecimal text, whichever the library writes, and nulls stay empty. Setup rereads every cell with ExcelDataReader.
/// </summary>
[MemoryDiagnoser]
public class ExcelDatabaseExportBenchmarks {
    private DatabaseTransferFixture _database = null!;

    [Params(1_000, 100_000)]
    public int RowCount { get; set; }

    [GlobalSetup(Target = nameof(OfficeIMO))]
    public void SetupOfficeIMO() => Setup("OfficeIMO", OfficeIMO);

    [GlobalSetup(Target = nameof(Sylvan))]
    public void SetupSylvan() => Setup("Sylvan.Data.Excel", Sylvan);

    [GlobalSetup(Target = nameof(SpreadCheetah))]
    public void SetupSpreadCheetah() => Setup("SpreadCheetah", SpreadCheetah);

    [GlobalSetup(Target = nameof(LargeXlsx))]
    public void SetupLargeXlsx() => Setup("LargeXlsx", LargeXlsx);

    [GlobalCleanup]
    public void Cleanup() => _database.Dispose();

    [Benchmark(Baseline = true)]
    [BenchmarkCategory("library:OfficeIMO", "case:Default")]
    public byte[] OfficeIMO() {
        using var output = new MemoryStream();
        using (var reader = _database.OpenOrders())
        using (var writer = ExcelDocument.CreateWriter(output, new ExcelWriterOptions { CreateTable = false, LeaveOpen = true })) {
            writer.WriteTable("Orders", reader);
        }
        return output.ToArray();
    }

    [Benchmark]
    [BenchmarkCategory("library:Sylvan.Data.Excel", "case:Default")]
    public byte[] Sylvan() {
        using var output = new MemoryStream();
        using (var reader = _database.OpenOrders())
        using (var writer = global::Sylvan.Data.Excel.ExcelDataWriter.Create(output, global::Sylvan.Data.Excel.ExcelWorkbookType.ExcelXml)) {
            writer.Write(reader, "Orders");
        }
        return output.ToArray();
    }

    [Benchmark]
    [BenchmarkCategory("library:SpreadCheetah", "case:Default")]
    public byte[] SpreadCheetah() => SpreadCheetahAsync().GetAwaiter().GetResult();

    private async Task<byte[]> SpreadCheetahAsync() {
        using var output = new MemoryStream();
        await using (var spreadsheet = await global::SpreadCheetah.Spreadsheet.CreateNewAsync(output)) {
            await spreadsheet.StartWorksheetAsync("Orders");
            using var reader = _database.OpenOrders();
            var cells = new DataCell[reader.FieldCount];
            for (int column = 0; column < cells.Length; column++) cells[column] = new DataCell(reader.GetName(column));
            await spreadsheet.AddRowAsync(cells);
            while (reader.Read()) {
                cells[0] = new DataCell(reader.GetInt64(0));
                cells[1] = reader.IsDBNull(1) ? default : new DataCell(reader.GetString(1));
                cells[2] = reader.IsDBNull(2) ? default : new DataCell(reader.GetString(2));
                cells[3] = new DataCell(reader.GetDouble(3));
                cells[4] = reader.IsDBNull(4) ? default : new DataCell(reader.GetString(4));
                cells[5] = new DataCell(reader.GetInt64(5));
                cells[6] = reader.IsDBNull(6) ? default : new DataCell(Convert.ToBase64String(reader.GetFieldValue<byte[]>(6)));
                await spreadsheet.AddRowAsync(cells);
            }
            await spreadsheet.FinishAsync();
        }
        return output.ToArray();
    }

    [Benchmark]
    [BenchmarkCategory("library:LargeXlsx", "case:Default")]
    public byte[] LargeXlsx() {
        using var output = new MemoryStream();
        using (var writer = new XlsxWriter(output, requireCellReferences: false))
        using (var reader = _database.OpenOrders()) {
            writer.BeginWorksheet("Orders").BeginRow();
            for (int column = 0; column < reader.FieldCount; column++) writer.Write(reader.GetName(column));
            while (reader.Read()) {
                writer.BeginRow().Write((double)reader.GetInt64(0));
                WriteText(1);
                WriteText(2);
                writer.Write(reader.GetDouble(3));
                WriteText(4);
                writer.Write((double)reader.GetInt64(5));
                if (reader.IsDBNull(6)) writer.Write();
                else writer.Write(Convert.ToBase64String(reader.GetFieldValue<byte[]>(6)));
            }

            void WriteText(int column) {
                if (reader.IsDBNull(column)) writer.Write();
                else writer.Write(reader.GetString(column));
            }
        }
        return output.ToArray();
    }

    private void Setup(string library, Func<byte[]> export) {
        _database = new DatabaseTransferFixture(RowCount);
        ExcelOutputValidation.Check(library, "Default",
            $"RowCount={RowCount}; ExcelDataReader reread the header and every cell of the query", () => Validate(export()));
    }

    private void Validate(byte[] workbook) {
        System.Text.Encoding.RegisterProvider(System.Text.CodePagesEncodingProvider.Instance);
        using var actual = global::ExcelDataReader.ExcelReaderFactory.CreateReader(new MemoryStream(workbook, writable: false));
        using var expected = _database.OpenOrders();
        if (!actual.Read()) throw new InvalidDataException("The header is missing.");
        for (int column = 0; column < expected.FieldCount; column++) {
            if (!Equals(actual.GetValue(column), expected.GetName(column))) throw new InvalidDataException($"Header {column + 1} is '{actual.GetValue(column)}'.");
        }
        int row = 0;
        while (expected.Read()) {
            row++;
            if (!actual.Read()) throw new InvalidDataException($"Row {row} is missing.");
            for (int column = 0; column < expected.FieldCount; column++) {
                object? wanted = expected.GetValue(column) switch {
                    DBNull => null,
                    byte[] bytes => Convert.ToBase64String(bytes),
                    long number => (double)number,
                    object other => other
                };
                object? cell = column < actual.FieldCount ? actual.GetValue(column) : null;
                if (cell is int whole) cell = (double)whole;
                // Sylvan writes binary values as hexadecimal text.
                if (column == 6 && cell is string text && text.StartsWith("0x", StringComparison.Ordinal)) {
                    cell = Convert.ToBase64String(Convert.FromHexString(text.AsSpan(2)));
                }
                if (!Equals(cell, wanted)) {
                    throw new InvalidDataException(string.Create(CultureInfo.InvariantCulture,
                        $"Row {row}, column {column + 1} is '{cell}' ({cell?.GetType().Name}) instead of '{wanted}'."));
                }
            }
        }
        if (actual.Read()) throw new InvalidDataException("The workbook has too many rows.");
    }
}

/// <summary>
/// An XLSX workbook read into a SQLite table: one prepared INSERT per row in one transaction, the same for every reader.
/// Setup compares the imported table with the source table in SQL.
/// </summary>
[MemoryDiagnoser]
public class ExcelDatabaseImportBenchmarks {
    private DatabaseTransferFixture _database = null!;
    private byte[] _workbook = [];

    [Params(1_000, 100_000)]
    public int RowCount { get; set; }

    [GlobalSetup(Target = nameof(OfficeIMO))]
    public void SetupOfficeIMO() => Setup("OfficeIMO", OfficeIMO);

    [GlobalSetup(Target = nameof(Sylvan))]
    public void SetupSylvan() => Setup("Sylvan.Data.Excel", Sylvan);

    [GlobalSetup(Target = nameof(ExcelDataReader))]
    public void SetupExcelDataReader() => Setup("ExcelDataReader", ExcelDataReader);

    [GlobalCleanup]
    public void Cleanup() => _database.Dispose();

    [Benchmark(Baseline = true)]
    [BenchmarkCategory("library:OfficeIMO", "case:Default")]
    public int OfficeIMO() {
        using var reader = ExcelDocument.OpenReader(new MemoryStream(_workbook, writable: false));
        return _database.Import(reader);
    }

    [Benchmark]
    [BenchmarkCategory("library:Sylvan.Data.Excel", "case:Default")]
    public int Sylvan() {
        using var reader = global::Sylvan.Data.Excel.ExcelDataReader.Create(
            new MemoryStream(_workbook, writable: false), global::Sylvan.Data.Excel.ExcelWorkbookType.ExcelXml);
        return _database.Import(reader);
    }

    [Benchmark]
    [BenchmarkCategory("library:ExcelDataReader", "case:Default")]
    public int ExcelDataReader() {
        using var reader = global::ExcelDataReader.ExcelReaderFactory.CreateReader(new MemoryStream(_workbook, writable: false));
        reader.Read();
        return _database.Import(reader);
    }

    private void Setup(string library, Func<int> import) {
        System.Text.Encoding.RegisterProvider(System.Text.CodePagesEncodingProvider.Instance);
        _database = new DatabaseTransferFixture(RowCount);
        using (var output = new MemoryStream()) {
            using (var reader = _database.OpenOrders())
            using (var writer = ExcelDocument.CreateWriter(output, new ExcelWriterOptions { CreateTable = false, LeaveOpen = true })) {
                writer.WriteTable("Orders", reader);
            }
            _workbook = output.ToArray();
        }
        ExcelOutputValidation.Check(library, "Default", $"RowCount={RowCount}; the imported table equals the source table", () => {
            import();
            _database.ValidateImport();
        });
    }
}
#endif
