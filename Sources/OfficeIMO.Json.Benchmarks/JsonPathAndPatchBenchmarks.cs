using System.Text.Json;
using System.Text.Json.Nodes;
using BenchmarkDotNet.Attributes;
using Microsoft.AspNetCore.JsonPatch.SystemTextJson;
using Newtonsoft.Json.Linq;
using ReferencePatch = Json.Patch;
using ReferencePath = Json.Path;

namespace OfficeIMO.Json.Benchmarks;

/// <summary>Counts the values a query selects from a model. Newtonsoft.Json reads the query each time, as it has no parsed form.</summary>
[MemoryDiagnoser]
public class JsonPathSelectBenchmarks {
    private readonly JsonData _data = JsonData.Parse(JsonWorkload.Valid);
    private readonly JsonNode _node = JsonNode.Parse(JsonWorkload.Valid)!;
    private readonly JToken _token = JToken.Parse(JsonWorkload.Valid);
    private JsonPath _query = null!;
    private ReferencePath.JsonPath _reference = null!;

    [Params(JsonPathWorkload.Names, JsonPathWorkload.Filter, JsonPathWorkload.Descendants, JsonPathWorkload.Slice)]
    public string Query { get; set; } = string.Empty;

    [GlobalSetup]
    public void Setup() {
        JsonPathWorkload.Validate();
        _query = JsonPath.Parse(Query);
        _reference = ReferencePath.JsonPath.Parse(Query);
    }

    [Benchmark(Baseline = true)]
    public int JsonPathNet() => _reference.Evaluate(_node).Matches.Count;

    [Benchmark]
    public int NewtonsoftJson() => _token.SelectTokens(Query).Count();

    [Benchmark]
    public int OfficeIMO() => _query.Select(_data).Count;
}

/// <summary>Reads every selected value and writes its normalized path.</summary>
[MemoryDiagnoser]
public class JsonPathLocationBenchmarks {
    private readonly JsonData _data = JsonData.Parse(JsonWorkload.Valid);
    private readonly JsonNode _node = JsonNode.Parse(JsonWorkload.Valid)!;
    private readonly JsonPath _query = JsonPath.Parse(JsonPathWorkload.Names);
    private readonly ReferencePath.JsonPath _reference = ReferencePath.JsonPath.Parse(JsonPathWorkload.Names);

    [GlobalSetup]
    public void Setup() => JsonPathWorkload.Validate();

    [Benchmark(Baseline = true)]
    public int JsonPathNet() => JsonPathWorkload.Matches(_reference, _node).Count;

    [Benchmark]
    public int OfficeIMO() => JsonPathWorkload.Matches(_query, _data).Count;
}

/// <summary>Reads a query.</summary>
[MemoryDiagnoser]
public class JsonPathParseBenchmarks {
    [Benchmark(Baseline = true)]
    public object JsonPathNet() => ReferencePath.JsonPath.Parse(JsonPathWorkload.Filter);

    [Benchmark]
    public object OfficeIMO() => JsonPath.Parse(JsonPathWorkload.Filter);
}

/// <summary>Reads the list, applies 120 operations to it and writes it.</summary>
[MemoryDiagnoser]
public class JsonPatchApplyBenchmarks {
    private readonly JsonPatch _patch = JsonPatch.Parse(JsonPatchWorkload.Patch);
    private readonly ReferencePatch.JsonPatch _reference = JsonSerializer.Deserialize<ReferencePatch.JsonPatch>(JsonPatchWorkload.Patch)!;
    private readonly JsonPatchDocument _microsoft = JsonSerializer.Deserialize<JsonPatchDocument>(JsonPatchWorkload.Patch)!;

    [GlobalSetup]
    public void Setup() => JsonPatchWorkload.Validate();

    [Benchmark(Baseline = true)]
    public string JsonPatchNet() => JsonPatchWorkload.Apply(_reference, JsonWorkload.Valid);

    [Benchmark]
    public string Microsoft() => JsonPatchWorkload.Apply(_microsoft, JsonWorkload.Valid);

    [Benchmark]
    public string OfficeIMO() => JsonPatchWorkload.Apply(_patch, JsonWorkload.Valid);
}

/// <summary>Applies 120 operations to a list read before, which stays as it is. Microsoft's library needs a copy for that.</summary>
[MemoryDiagnoser]
public class JsonPatchApplyToModelBenchmarks {
    private readonly JsonPatch _patch = JsonPatch.Parse(JsonPatchWorkload.Patch);
    private readonly ReferencePatch.JsonPatch _reference = JsonSerializer.Deserialize<ReferencePatch.JsonPatch>(JsonPatchWorkload.Patch)!;
    private readonly JsonPatchDocument _microsoft = JsonSerializer.Deserialize<JsonPatchDocument>(JsonPatchWorkload.Patch)!;
    private readonly JsonData _data = JsonData.Parse(JsonWorkload.Valid);
    private readonly JsonNode _node = JsonNode.Parse(JsonWorkload.Valid)!;

    [GlobalSetup]
    public void Setup() => JsonPatchWorkload.Validate();

    [Benchmark(Baseline = true)]
    public object JsonPatchNet() => _reference.Apply(_node).Result!;

    [Benchmark]
    public object Microsoft() {
        JsonNode copy = _node.DeepClone();
        _microsoft.ApplyTo(copy);
        return copy;
    }

    [Benchmark]
    public object OfficeIMO() => _patch.Apply(_data);
}

/// <summary>Reads a patch of 120 operations.</summary>
[MemoryDiagnoser]
public class JsonPatchParseBenchmarks {
    [Benchmark(Baseline = true)]
    public object JsonPatchNet() => JsonSerializer.Deserialize<ReferencePatch.JsonPatch>(JsonPatchWorkload.Patch)!;

    [Benchmark]
    public object Microsoft() => JsonSerializer.Deserialize<JsonPatchDocument>(JsonPatchWorkload.Patch)!;

    [Benchmark]
    public object OfficeIMO() => JsonPatch.Parse(JsonPatchWorkload.Patch);
}

/// <summary>Builds the patch of 40 operations between two lists. Microsoft's library has no such function.</summary>
[MemoryDiagnoser]
public class JsonPatchCreateBenchmarks {
    private readonly JsonData _source = JsonData.Parse(JsonWorkload.Valid), _target = JsonData.Parse(JsonPatchWorkload.Edited);
    private readonly JsonNode _sourceNode = JsonNode.Parse(JsonWorkload.Valid)!, _targetNode = JsonNode.Parse(JsonPatchWorkload.Edited)!;

    [GlobalSetup]
    public void Setup() => JsonPatchWorkload.Validate();

    [Benchmark(Baseline = true)]
    public object JsonPatchNet() => ReferencePatch.PatchExtensions.CreatePatch(_sourceNode, _targetNode);

    [Benchmark]
    public object OfficeIMO() => JsonPatch.Create(_source, _target);
}
