using System.Globalization;
using System.Text.Json;
using System.Text.Json.Nodes;
using Microsoft.AspNetCore.JsonPatch.SystemTextJson;
using Reference = Json.Patch;

namespace OfficeIMO.Json.Benchmarks;

/// <summary>A patch with all six operations for the valid list, and an edited list to build a patch for.</summary>
internal static class JsonPatchWorkload {
    /// <summary>120 operations, 20 of each kind, that all change or read other records.</summary>
    internal static readonly string Patch = CreatePatch();

    /// <summary>The valid list with 20 other prices, 10 tags added and 10 zip codes removed.</summary>
    internal static readonly string Edited = CreateEdited();

    private static string CreatePatch() {
        var operations = new List<string>();
        for (int i = 0; i < 20; i++) {
            string record = "/" + (i * 40 + 5).ToString(CultureInfo.InvariantCulture);
            string other = "/" + (i * 40 + 6).ToString(CultureInfo.InvariantCulture);
            operations.Add($$"""{"op":"test","path":"{{record}}/status","value":"open"}""");
            operations.Add($$"""{"op":"replace","path":"{{record}}/price","value":9.5}""");
            operations.Add($$"""{"op":"add","path":"{{record}}/tags/1","value":"x"}""");
            operations.Add($$"""{"op":"remove","path":"{{record}}/email"}""");
            operations.Add($$"""{"op":"copy","from":"{{record}}/address","path":"{{other}}/billing"}""");
            operations.Add($$"""{"op":"move","from":"{{other}}/name","path":"{{other}}/title"}""");
        }
        return "[" + string.Join(",", operations) + "]";
    }

    private static string CreateEdited() {
        JsonArray list = JsonNode.Parse(JsonWorkload.Valid)!.AsArray();
        for (int i = 0; i < 20; i++) list[i * 50 + 3]!["price"] = 9.5;
        for (int i = 0; i < 10; i++) {
            list[i * 100 + 20]!["tags"]!.AsArray().Add("d");
            list[i * 100 + 30]!["address"]!.AsObject().Remove("zip");
        }
        return list.ToJsonString();
    }

    internal static string Apply(JsonPatch patch, string json) => patch.Apply(JsonData.Parse(json)).ToString();

    internal static string Apply(Reference.JsonPatch patch, string json) => patch.Apply(JsonNode.Parse(json)).Result!.ToJsonString();

    /// <summary>Microsoft's library changes the model it gets.</summary>
    internal static string Apply(JsonPatchDocument patch, string json) {
        JsonNode node = JsonNode.Parse(json)!;
        patch.ApplyTo(node);
        return node.ToJsonString();
    }

    /// <summary>Throws unless the libraries give the same patched list, and each built patch leads to the edited one.</summary>
    internal static void Validate() {
        JsonNode? expected = JsonNode.Parse(Apply(JsonPatch.Parse(Patch), JsonWorkload.Valid));
        JsonNode edited = JsonNode.Parse(Edited)!, source = JsonNode.Parse(JsonWorkload.Valid)!;
        string other = Apply(JsonSerializer.Deserialize<Reference.JsonPatch>(Patch)!, JsonWorkload.Valid);
        string microsoft = Apply(JsonSerializer.Deserialize<JsonPatchDocument>(Patch)!, JsonWorkload.Valid);
        if (JsonNode.DeepEquals(expected, source) || !JsonNode.DeepEquals(expected, JsonNode.Parse(other)) || !JsonNode.DeepEquals(expected, JsonNode.Parse(microsoft))) {
            throw new InvalidOperationException("The libraries do not give the same patched list.");
        }
        JsonNode model = JsonNode.Parse(JsonWorkload.Valid)!;
        if (!JsonNode.DeepEquals(expected, JsonSerializer.Deserialize<Reference.JsonPatch>(Patch)!.Apply(model).Result) || !JsonNode.DeepEquals(model, source)) {
            throw new InvalidOperationException("JsonPatch.Net does not leave the list it patches as it is.");
        }
        JsonPatch built = JsonPatch.Create(JsonData.Parse(JsonWorkload.Valid), JsonData.Parse(Edited));
        Reference.JsonPatch reference = Reference.PatchExtensions.CreatePatch(source, edited);
        if (built.ToJsonData().Items.Count != 40 || reference.Operations.Count != 40
            || !JsonNode.DeepEquals(edited, JsonNode.Parse(Apply(built, JsonWorkload.Valid)))
            || !JsonNode.DeepEquals(edited, JsonNode.Parse(Apply(reference, JsonWorkload.Valid)))) {
            throw new InvalidOperationException("A built patch does not lead to the edited list with 40 operations.");
        }
    }
}
