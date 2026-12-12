using BenchmarkDotNet.Attributes;

namespace OfficeIMO.Toml.Benchmarks;

/// <summary>Measures the cost of reading every scalar for the first time at different depths.</summary>
[MemoryDiagnoser]
public class TomlDepthBenchmarks {
    private const int Count = 8192;
    private string _input = string.Empty;

    [Params(1, 56)]
    public int Depth { get; set; }

    [GlobalSetup]
    public void Setup() {
        _input = "values = " + new string('[', Depth) + string.Join(",", Enumerable.Repeat("123", Count)) + new string(']', Depth);
        if (LoadAndSum() != 123L * Count) throw new InvalidDataException("Incorrect TOML array sum.");
    }

    [Benchmark]
    public long LoadAndSum() {
        using var document = TomlDocument.Parse(_input);
        TomlArray items = document.Root["values"].AsArray();
        for (int i = 1; i < Depth; i++) items = items[0].AsArray();
        long sum = 0;
        foreach (TomlNode item in items) sum += (long)item.AsValue().Value;
        return sum;
    }
}
