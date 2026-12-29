using BenchmarkDotNet.Attributes;
using OfficeIMO.Benchmarks;
using OfficeIMO.Data.Parquet;

/// <summary>
/// The Parquet counterpart of the Excel and CSV database lanes: a SQLite query written to Parquet, and that file read
/// into a SQLite table. Setup compares the imported table with the source table in SQL.
/// </summary>
[MemoryDiagnoser]
public class ParquetDatabaseTransferBenchmarks {
    private DatabaseTransferFixture _database = null!;
    private byte[] _file = [];

    [Params(1_000, 100_000)]
    public int RowCount { get; set; }

    [GlobalSetup]
    public void Setup() {
        _database = new DatabaseTransferFixture(RowCount);
        _file = Export();
        Import();
        _database.ValidateImport();
    }

    [GlobalCleanup]
    public void Cleanup() => _database.Dispose();

    [Benchmark]
    public byte[] Export() {
        using var output = new MemoryStream();
        using (var reader = _database.OpenOrders()) ParquetFile.Write(output, reader);
        return output.ToArray();
    }

    [Benchmark]
    public int Import() {
        using var reader = ParquetFile.Open(new MemoryStream(_file, writable: false));
        return _database.Import(reader);
    }
}
