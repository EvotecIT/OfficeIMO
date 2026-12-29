using System.Globalization;
using System.Text;
using BenchmarkDotNet.Attributes;
using OfficeIMO.Benchmarks;

namespace OfficeIMO.Csv.Benchmarks;

/// <summary>
/// A SQLite query written to in-memory UTF-8 CSV, including the time the database needs to run it. Binary values become
/// Base64 text and nulls stay empty. Setup imports every output again and compares the tables in SQL.
/// </summary>
[MemoryDiagnoser]
public class CsvDatabaseExportBenchmarks
{
    private DatabaseTransferFixture _database = null!;

    [Params(1_000, 100_000)]
    public int RowCount { get; set; }

    [GlobalSetup(Target = nameof(OfficeIMO))]
    public void SetupOfficeIMO() => Setup("OfficeIMO", OfficeIMO);

    [GlobalSetup(Target = nameof(Sylvan))]
    public void SetupSylvan() => Setup("Sylvan.Data.Csv", Sylvan);

    [GlobalSetup(Target = nameof(CsvHelper))]
    public void SetupCsvHelper() => Setup("CsvHelper", CsvHelper);

    [GlobalCleanup]
    public void Cleanup() => _database.Dispose();

    [Benchmark(Baseline = true)]
    [BenchmarkCategory("library:OfficeIMO", "case:Default")]
    public byte[] OfficeIMO()
    {
        using var output = new MemoryStream();
        using (var reader = _database.OpenOrders())
        {
            CsvDocument.WriteDataReader(output, reader, new CsvSaveOptions { NewLine = "\n" });
        }
        return output.ToArray();
    }

    [Benchmark]
    [BenchmarkCategory("library:Sylvan.Data.Csv", "case:Default")]
    public byte[] Sylvan()
    {
        using var output = new MemoryStream();
        using (var reader = _database.OpenOrders())
        using (var text = new StreamWriter(output, new UTF8Encoding(false), leaveOpen: true))
        using (var writer = global::Sylvan.Data.Csv.CsvDataWriter.Create(text, new global::Sylvan.Data.Csv.CsvDataWriterOptions { NewLine = "\n" }))
        {
            writer.Write(reader);
        }
        return output.ToArray();
    }

    [Benchmark]
    [BenchmarkCategory("library:CsvHelper", "case:Default")]
    public byte[] CsvHelper()
    {
        using var output = new MemoryStream();
        using (var reader = _database.OpenOrders())
        using (var text = new StreamWriter(output, new UTF8Encoding(false), leaveOpen: true))
        using (var writer = new global::CsvHelper.CsvWriter(text,
            new global::CsvHelper.Configuration.CsvConfiguration(CultureInfo.InvariantCulture) { NewLine = "\n" }))
        {
            for (int column = 0; column < reader.FieldCount; column++) writer.WriteField(reader.GetName(column));
            writer.NextRecord();
            while (reader.Read())
            {
                writer.WriteField(reader.GetInt64(0));
                writer.WriteField(reader.IsDBNull(1) ? null : reader.GetString(1));
                writer.WriteField(reader.IsDBNull(2) ? null : reader.GetString(2));
                writer.WriteField(reader.GetDouble(3));
                writer.WriteField(reader.IsDBNull(4) ? null : reader.GetString(4));
                writer.WriteField(reader.GetInt64(5));
                writer.WriteField(reader.IsDBNull(6) ? null : Convert.ToBase64String(reader.GetFieldValue<byte[]>(6)));
                writer.NextRecord();
            }
        }
        return output.ToArray();
    }

    private void Setup(string library, Func<byte[]> export)
    {
        _database = new DatabaseTransferFixture(RowCount);
        CsvDatabaseTransferValidation.Check(library, RowCount, () =>
        {
            using var reader = global::Sylvan.Data.Csv.CsvDataReader.Create(new StreamReader(new MemoryStream(export())));
            for (int column = 0; column < DatabaseTransferFixture.Columns.Length; column++)
            {
                if (reader.GetName(column) != DatabaseTransferFixture.Columns[column])
                {
                    throw new InvalidDataException($"Header {column + 1} is '{reader.GetName(column)}'.");
                }
            }
            _database.Import(reader);
            _database.ValidateImport();
        });
    }
}

/// <summary>
/// A UTF-8 CSV file read into a SQLite table: one prepared INSERT per row in one transaction, the same for every reader.
/// Setup compares the imported table with the source table in SQL.
/// </summary>
[MemoryDiagnoser]
public class CsvDatabaseImportBenchmarks
{
    private DatabaseTransferFixture _database = null!;
    private byte[] _csv = [];

    [Params(1_000, 100_000)]
    public int RowCount { get; set; }

    [GlobalSetup(Target = nameof(OfficeIMO))]
    public void SetupOfficeIMO() => Setup("OfficeIMO", OfficeIMO);

    [GlobalSetup(Target = nameof(Sylvan))]
    public void SetupSylvan() => Setup("Sylvan.Data.Csv", Sylvan);

    [GlobalSetup(Target = nameof(CsvHelper))]
    public void SetupCsvHelper() => Setup("CsvHelper", CsvHelper);

    [GlobalCleanup]
    public void Cleanup() => _database.Dispose();

    [Benchmark(Baseline = true)]
    [BenchmarkCategory("library:OfficeIMO", "case:Default")]
    public int OfficeIMO()
    {
        using var reader = CsvDocument.OpenReader(new MemoryStream(_csv, writable: false));
        return _database.Import(reader);
    }

    [Benchmark]
    [BenchmarkCategory("library:Sylvan.Data.Csv", "case:Default")]
    public int Sylvan()
    {
        using var reader = global::Sylvan.Data.Csv.CsvDataReader.Create(new StreamReader(new MemoryStream(_csv, writable: false)));
        return _database.Import(reader);
    }

    [Benchmark]
    [BenchmarkCategory("library:CsvHelper", "case:Default")]
    public int CsvHelper()
    {
        using var csv = new global::CsvHelper.CsvReader(new StreamReader(new MemoryStream(_csv, writable: false)), CultureInfo.InvariantCulture);
        using var reader = new global::CsvHelper.CsvDataReader(csv);
        return _database.Import(reader);
    }

    private void Setup(string library, Func<int> import)
    {
        _database = new DatabaseTransferFixture(RowCount);
        using (var output = new MemoryStream())
        {
            using (var reader = _database.OpenOrders())
            {
                CsvDocument.WriteDataReader(output, reader, new CsvSaveOptions { NewLine = "\n" });
            }
            _csv = output.ToArray();
        }
        CsvDatabaseTransferValidation.Check(library, RowCount, () =>
        {
            import();
            _database.ValidateImport();
        });
    }
}

internal static class CsvDatabaseTransferValidation
{
    internal static void Check(string library, int rows, Action validate)
    {
        string detail = $"RowCount={rows}; the imported table equals the source table";
        try
        {
            validate();
        }
        catch (Exception exception)
        {
            BenchmarkOutputValidationLog.Failed(library, detail + ": " + exception.Message, "Default");
            throw;
        }
        BenchmarkOutputValidationLog.Passed(library, detail, "Default");
    }
}
