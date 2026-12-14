using BenchmarkDotNet.Attributes;
using BenchmarkDotNet.Running;
using OfficeIMO.Data.Parquet;

BenchmarkSwitcher.FromAssembly(typeof(ParquetBenchmarks).Assembly).Run(args);

[MemoryDiagnoser]
public class ParquetBenchmarks {
    private static readonly ParquetField[] Schema = {
        ParquetField.Primitive("id", ParquetType.Int32, false),
        ParquetField.Primitive("label", ParquetType.String)
    };

    private byte[] _file = Array.Empty<byte>();
    private int[] _ids = Array.Empty<int>();
    private string?[] _labels = Array.Empty<string?>();

    [Params(100_000)]
    public int Rows { get; set; }

    [GlobalSetup]
    public void Setup() {
        _ids = Enumerable.Range(0, Rows).ToArray();
        _labels = _ids.Select(Label).ToArray();
        _file = CreateFile();
        if (WriteColumns() != _file.Length) throw new InvalidDataException("The column writer produced a different file.");
        if (Read() != (long)Rows * (Rows - 1) / 2) throw new InvalidDataException("Incorrect benchmark data.");
    }

    [Benchmark]
    public int Write() => CreateFile().Length;

    [Benchmark]
    public int WriteColumns() {
        using var stream = new MemoryStream();
        using (var writer = ParquetDocument.CreateColumns(stream, Schema)) {
            writer.WriteColumn(_ids);
            writer.WriteColumn(_labels);
        }
        return (int)stream.Length;
    }

    [Benchmark]
    public long Read() {
        using var reader = ParquetDocument.Open(new MemoryStream(_file, false), new ParquetReadOptions { Columns = new[] { "id" } });
        long sum = 0;
        while (reader.Read()) sum += reader.GetInt32(0);
        return sum;
    }

    [Benchmark]
    public long ReadColumn() {
        using var columns = ParquetDocument.OpenColumns(new MemoryStream(_file, false), new ParquetReadOptions { Columns = new[] { "id" } });
        long sum = 0;
        for (int group = 0; group < columns.RowGroupCount; group++)
            foreach (int id in columns.ReadColumn<int>(group, 0).Values.ToArray()) sum += id;
        return sum;
    }

    private byte[] CreateFile() {
        using var stream = new MemoryStream();
        ParquetDocument.Write(stream, Enumerable.Range(0, Rows), Schema, i => new object?[] { i, Label(i) });
        return stream.ToArray();
    }

    private static string? Label(int i) => i % 13 == 0 ? null : "category " + (i % 7);
}
