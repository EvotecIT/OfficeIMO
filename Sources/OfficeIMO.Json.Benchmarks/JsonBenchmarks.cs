using System.Text.Json;
using BenchmarkDotNet.Attributes;
using Reference = Json.Schema;

namespace OfficeIMO.Json.Benchmarks;

/// <summary>Reads the list into a model. System.Text.Json keeps the text and records no line or column.</summary>
[MemoryDiagnoser]
public class JsonParseBenchmarks {
    [Benchmark(Baseline = true)]
    public int SystemTextJson() {
        using JsonDocument document = JsonDocument.Parse(JsonWorkload.Valid);
        return document.RootElement.GetArrayLength();
    }

    [Benchmark]
    public int OfficeIMO() => JsonData.Parse(JsonWorkload.Valid).Items.Count;
}

/// <summary>Answers yes or no for a valid list, from its text and from a model read before.</summary>
[MemoryDiagnoser]
public class JsonSchemaCheckBenchmarks {
    private readonly JsonSchema _schema = JsonSchema.Parse(JsonWorkload.Schema);
    private readonly Reference.JsonSchema _reference = Reference.JsonSchema.FromText(JsonWorkload.Schema);
    private readonly JsonData _data = JsonData.Parse(JsonWorkload.Valid);
    private readonly JsonElement _element = JsonDocument.Parse(JsonWorkload.Valid).RootElement;

    [GlobalSetup]
    public void Setup() => JsonWorkload.Validate();

    [Benchmark(Baseline = true)]
    public bool JsonSchemaNet() => _reference.Evaluate(_element, JsonWorkload.Flag).IsValid;

    [Benchmark]
    public bool OfficeIMO() => _schema.IsValid(_data);

    [Benchmark]
    public bool JsonSchemaNetWithParse() {
        using JsonDocument document = JsonDocument.Parse(JsonWorkload.Valid);
        return _reference.Evaluate(document.RootElement, JsonWorkload.Flag).IsValid;
    }

    [Benchmark]
    public bool OfficeIMOWithParse() => _schema.IsValid(JsonData.Parse(JsonWorkload.Valid));
}

/// <summary>Lists the 20 errors of an invalid list.</summary>
[MemoryDiagnoser]
public class JsonSchemaErrorBenchmarks {
    private readonly JsonSchema _schema = JsonSchema.Parse(JsonWorkload.Schema);
    private readonly Reference.JsonSchema _reference = Reference.JsonSchema.FromText(JsonWorkload.Schema);
    private readonly JsonData _data = JsonData.Parse(JsonWorkload.Invalid);
    private readonly JsonElement _element = JsonDocument.Parse(JsonWorkload.Invalid).RootElement;

    [GlobalSetup]
    public void Setup() => JsonWorkload.Validate();

    [Benchmark(Baseline = true)]
    public int JsonSchemaNet() => JsonWorkload.CountErrors(_reference.Evaluate(_element, JsonWorkload.List));

    [Benchmark]
    public int OfficeIMO() => _schema.Validate(_data).Findings.Count;
}
